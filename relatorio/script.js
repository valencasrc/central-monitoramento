let workbookAtual = null;
let dadosAtuais = null;

const arquivoExcel = document.getElementById("arquivoExcel");
const dataRelatorio = document.getElementById("dataRelatorio");
const btnGerar = document.getElementById("btnGerar");
const btnCopiarTudo = document.getElementById("btnCopiarTudo");
const btnCopiarOS = document.getElementById("btnCopiarOS");
const btnCopiarItens = document.getElementById("btnCopiarItens");
const btnCopiarSemFoto = document.getElementById("btnCopiarSemFoto");
const btnCopiarSemPlug = document.getElementById("btnCopiarSemPlug");
const btnCopiarPlugParcial = document.getElementById("btnCopiarPlugParcial");
const btnGerarWord = document.getElementById("btnGerarWord");
const contratoRelatorio = document.getElementById("contratoRelatorio");
const gerenteRelatorio = document.getElementById("gerenteRelatorio");
const numeroRelatorio = document.getElementById("numeroRelatorio");
const encarregadoRelatorio = document.getElementById("encarregadoRelatorio");
const monitorRelatorio = document.getElementById("monitorRelatorio");
const btnLimpar = document.getElementById("btnLimpar");
const resultado = document.getElementById("resultado");
const statusEl = document.getElementById("status");
const tabelaItensBody = document.querySelector("#tabelaItens tbody");
const tabelaSemFotoBody = document.querySelector("#tabelaSemFoto tbody");
const tabelaSemPlugBody = document.querySelector("#tabelaSemPlug tbody");
const tabelaPlugParcialBody = document.querySelector("#tabelaPlugParcial tbody");
const listaOS = document.getElementById("listaOS");

const mVeiculos = document.getElementById("mVeiculos");
const mOS = document.getElementById("mOS");
const mPrevistos = document.getElementById("mPrevistos");
const mNao = document.getElementById("mNao");
const mSemFoto = document.getElementById("mSemFoto");
const mSemPlug = document.getElementById("mSemPlug");
const mPlugParcial = document.getElementById("mPlugParcial");

dataRelatorio.value = new Date().toISOString().slice(0, 10);
atualizarNumeroRelatorio();
dataRelatorio.addEventListener("change", atualizarNumeroRelatorio);

document.getElementById("exemplo").addEventListener("click", async (event) => {
  const button = event.currentTarget;
  button.disabled = true;
  try {
    const response = await fetch("../exemplos/planilha-geral.xlsx");
    if (!response.ok) throw new Error("HTTP " + response.status);
    workbookAtual = XLSX.read(await response.arrayBuffer(), { type: "array", cellDates: true });
    arquivoExcel.value = "";
    dataRelatorio.value = "2026-12-04";
    atualizarNumeroRelatorio();
    statusEl.textContent = "Amostra de dezembro de 2026 • dados fictícios";
    btnGerar.click();
  } catch (error) {
    statusEl.textContent = "Não foi possível abrir o exemplo. Confira sua conexão ou selecione um Excel.";
    console.error(error);
  } finally {
    button.disabled = false;
  }
});

arquivoExcel.addEventListener("change", async (event) => {
  const file = event.target.files[0];

  if (!file) {
    workbookAtual = null;
    statusEl.textContent = "Aguardando planilha...";
    return;
  }

  try {
    statusEl.textContent = "Lendo planilha...";
    const buffer = await file.arrayBuffer();
    workbookAtual = XLSX.read(buffer, { type: "array", cellDates: true });
    statusEl.textContent = `Planilha carregada: ${file.name}`;
  } catch (error) {
    console.error(error);
    statusEl.textContent = "Erro ao ler a planilha.";
    alert("Não consegui ler o Excel. Confira se o arquivo está no formato .xlsx ou .xls.");
  }
});

btnGerar.addEventListener("click", () => {
  if (!workbookAtual) {
    alert("Selecione uma planilha primeiro.");
    return;
  }

  if (!dataRelatorio.value) {
    alert("Escolha a data do relatório.");
    return;
  }

  try {
    const dataBR = isoParaBR(dataRelatorio.value);
    dadosAtuais = processarWorkbook(workbookAtual, dataBR);

    resultado.textContent = montarRelatorioTexto(dadosAtuais, dataBR);
    renderizarTudo(dadosAtuais);

    habilitarBotoes(true);
    statusEl.textContent = "Informações geradas com sucesso.";
  } catch (error) {
    console.error(error);
    resultado.textContent = "Erro ao processar a planilha. Abra o console do navegador para detalhes.";
    statusEl.textContent = "Erro ao processar.";
  }
});

btnCopiarTudo.addEventListener("click", async () => {
  await copiar(resultado.textContent, "Texto completo copiado.");
});

btnCopiarOS.addEventListener("click", async () => {
  if (!dadosAtuais) return;
  const texto = dadosAtuais.osDistribuidas.join("\n");
  await copiar(texto, "O.S. distribuídas copiadas em coluna.");
});

btnCopiarItens.addEventListener("click", async () => {
  if (!dadosAtuais) return;
  const linhas = dadosAtuais.osStats.map(item =>
    `${item.os}\t${item.previstos}\t${item.naoRealizados}`
  );
  await copiar(linhas.join("\n"), "Tabela de itens copiada em colunas.");
});

btnCopiarSemFoto.addEventListener("click", async () => {
  if (!dadosAtuais) return;
  const linhas = dadosAtuais.osSemFoto.map(item =>
    `${item.os}\t${item.motorista || "verificar motorista"}`
  );
  await copiar(linhas.join("\n"), "Tabela de O.S. sem foto copiada em colunas.");
});

btnCopiarSemPlug.addEventListener("click", async () => {
  if (!dadosAtuais) return;
  const linhas = dadosAtuais.osSemPlug.map(item =>
    `${item.os}	${item.motorista || "verificar motorista"}`
  );
  await copiar(linhas.join("\n"), "Tabela de O.S. sem uso do PLUG copiada em colunas.");
});

btnCopiarPlugParcial.addEventListener("click", async () => {
  if (!dadosAtuais) return;
  const linhas = dadosAtuais.osPlugParcial.map(item =>
    `${item.os}	${item.motorista || "verificar motorista"}`
  );
  await copiar(linhas.join("\n"), "Tabela de O.S. parcialmente no PLUG copiada em colunas.");
});

btnGerarWord.addEventListener("click", async () => {
  if (!dadosAtuais) {
    alert("Gere as informações primeiro.");
    return;
  }

  try {
    statusEl.textContent = "Gerando Word pelo modelo original...";
    await gerarWordRelatorioModelo(dadosAtuais);
    statusEl.textContent = "Word gerado no modelo original.";
  } catch (error) {
    console.error(error);
    statusEl.textContent = "Erro ao gerar o Word.";
    alert("Não consegui gerar o Word. Confira se a biblioteca JSZip carregou e se o navegador tem acesso à internet para carregar as bibliotecas.");
  }
});

btnLimpar.addEventListener("click", () => {
  arquivoExcel.value = "";
  workbookAtual = null;
  dadosAtuais = null;
  resultado.textContent = "As informações aparecerão aqui.";
  tabelaItensBody.innerHTML = `<tr><td colspan="3">Aguardando geração...</td></tr>`;
  tabelaSemFotoBody.innerHTML = `<tr><td colspan="2">Aguardando geração...</td></tr>`;
  tabelaSemPlugBody.innerHTML = `<tr><td colspan="2">Aguardando geração...</td></tr>`;
  tabelaPlugParcialBody.innerHTML = `<tr><td colspan="2">Aguardando geração...</td></tr>`;
  listaOS.innerHTML = `<span class="empty">Aguardando geração...</span>`;
  mVeiculos.textContent = "-";
  mOS.textContent = "-";
  mPrevistos.textContent = "-";
  mNao.textContent = "-";
  mSemFoto.textContent = "-";
  mSemPlug.textContent = "-";
  mPlugParcial.textContent = "-";
  habilitarBotoes(false);
  statusEl.textContent = "Aguardando planilha...";
});

function processarWorkbook(wb, dataBR) {
  const revisao = lerAbaInteligente(wb, "REVISÃO_VIAGENS");
  const peso = lerAbaInteligente(wb, "PESO_DIARIO");
  const paraDesvio = lerAbaInteligente(wb, "PARA_DESVIO");

  const revisaoDia = filtrarPorData(revisao, ["DATA"], dataBR);
  // Ocorrências permanecem em revisaoDia; só os itens próprios entram nos previstos.
  const revisaoItensDia = revisaoDia.filter(row => window.CMDataEngine.isOSItem(row));
  const pesoDia = filtrarPorData(peso, ["DATA DESCARREGO", "DATA"], dataBR);
  const paraDesvioDia = filtrarPorData(paraDesvio, ["DATA"], dataBR);

  const osDistribuidas = extrairUnicos(revisaoDia, ["Nº O.S.", "NÚM. O.S.", "OS", "O.S.", "Nº OS"])
    .sort(ordenarNumerosTexto);

  const veiculosMonitorados = extrairUnicos(revisaoDia, ["PLACA", "PLACA DO VEÍCULO", "PLACA DO VEICULO"]).length ||
                              extrairUnicos(pesoDia, ["PLACA DO VEÍCULO", "PLACA DO VEICULO", "PLACA"]).length;

  const osStats = montarItensPrevistosNaoRealizados(revisaoItensDia);
  const totalNaoSemJust = osStats.reduce((acc, item) => acc + item.naoRealizados, 0);

  const paradasForaRota = revisaoDia.filter(row => normalizar(row["STATUS"]) === "PARADA FORA DE ROTA");
  const desvios = revisaoDia.filter(row => normalizar(row["STATUS"]) === "DESVIO");
  const motoristasPorOS = montarMotoristasPorOS(pesoDia);
  const mapaMotoristas = new Map(motoristasPorOS.map(x => [String(x.os), x.motorista]));

  const ocorrenciasPlug = identificarOcorrenciasPlug(revisaoItensDia, mapaMotoristas);
  const osSemPlug = ocorrenciasPlug.osSemPlug;
  const osPlugParcial = ocorrenciasPlug.osPlugParcial;

  // Toda O.S. que tem NÃO COLETADO SEM JUSTIFICATIVA entra como O.S. sem foto de caçamba cheia.
  const osSemFoto = osStats
    .filter(x => x.naoRealizados > 0)
    .map(x => ({
      os: x.os,
      motorista: mapaMotoristas.get(String(x.os)) || ""
    }));

  return {
    dataBR,
    veiculosMonitorados,
    osDistribuidas,
    osNaoDistribuidas: [],
    itensPrevistos: revisaoItensDia.length,
    osStats,
    totalNaoSemJust,
    osSemFoto,
    osSemPlug,
    osPlugParcial,
    paradasForaRota,
    desvios,
    paraDesvioDia,
    motoristasPorOS,
    debug: {
      revisaoDia: revisaoDia.length,
      revisaoItensDia: revisaoItensDia.length,
      pesoDia: pesoDia.length,
      paraDesvioDia: paraDesvioDia.length
    }
  };
}

function renderizarTudo(dados) {
  mVeiculos.textContent = dados.veiculosMonitorados;
  mOS.textContent = dados.osDistribuidas.length;
  mPrevistos.textContent = dados.itensPrevistos;
  mNao.textContent = dados.totalNaoSemJust;
  mSemFoto.textContent = dados.osSemFoto.length;
  mSemPlug.textContent = dados.osSemPlug.length;
  mPlugParcial.textContent = dados.osPlugParcial.length;

  renderizarListaOS(dados.osDistribuidas);
  renderizarTabelaItens(dados.osStats);
  renderizarTabelaSemFoto(dados.osSemFoto);
  renderizarTabelaSemPlug(dados.osSemPlug);
  renderizarTabelaPlugParcial(dados.osPlugParcial);
}

function renderizarListaOS(osList) {
  if (!osList.length) {
    listaOS.innerHTML = `<span class="empty">Nenhuma O.S. encontrada para essa data.</span>`;
    return;
  }
  listaOS.innerHTML = osList.map(os => `<span class="chip">${escapeHtml(os)}</span>`).join("");
}

function renderizarTabelaItens(osStats) {
  if (!osStats || !osStats.length) {
    tabelaItensBody.innerHTML = `<tr><td colspan="3">Nenhuma O.S. encontrada para essa data.</td></tr>`;
    return;
  }

  tabelaItensBody.innerHTML = osStats.map(item => `
    <tr>
      <td>${escapeHtml(item.os)}</td>
      <td>${escapeHtml(item.previstos)}</td>
      <td>${escapeHtml(item.naoRealizados)}</td>
    </tr>
  `).join("");
}

function renderizarTabelaSemFoto(osSemFoto) {
  if (!osSemFoto || !osSemFoto.length) {
    tabelaSemFotoBody.innerHTML = `<tr><td colspan="2">Nenhuma O.S. sem foto identificada pela regra.</td></tr>`;
    return;
  }

  tabelaSemFotoBody.innerHTML = osSemFoto.map(item => `
    <tr>
      <td>${escapeHtml(item.os)}</td>
      <td>${escapeHtml(item.motorista || "verificar motorista")}</td>
    </tr>
  `).join("");
}

function renderizarTabelaSemPlug(osSemPlug) {
  if (!osSemPlug || !osSemPlug.length) {
    tabelaSemPlugBody.innerHTML = `<tr><td colspan="2">Nenhuma O.S. sem uso do PLUG identificada pela regra.</td></tr>`;
    return;
  }

  tabelaSemPlugBody.innerHTML = osSemPlug.map(item => `
    <tr>
      <td>${escapeHtml(item.os)}</td>
      <td>${escapeHtml(item.motorista || "verificar motorista")}</td>
    </tr>
  `).join("");
}

function renderizarTabelaPlugParcial(osPlugParcial) {
  if (!osPlugParcial || !osPlugParcial.length) {
    tabelaPlugParcialBody.innerHTML = `<tr><td colspan="2">Nenhuma O.S. parcialmente no PLUG identificada pela regra.</td></tr>`;
    return;
  }

  tabelaPlugParcialBody.innerHTML = osPlugParcial.map(item => `
    <tr>
      <td>${escapeHtml(item.os)}</td>
      <td>${escapeHtml(item.motorista || "verificar motorista")}</td>
    </tr>
  `).join("");
}

function identificarOcorrenciasPlug(revisaoDia, mapaMotoristas) {
  const grupos = new Map();

  for (const row of revisaoDia) {
    const colOS = encontrarColuna(row, ["Nº O.S.", "NÚM. O.S.", "OS", "O.S.", "Nº OS"]);
    if (!colOS) continue;

    const os = limparValor(row[colOS]);
    if (!os) continue;

    if (!grupos.has(os)) {
      grupos.set(os, {
        os,
        temNaoColetadoSemJustificativa: false,
        temColetadoNormal: false,
        temColetadoComDadosPerdidos: false
      });
    }

    const grupo = grupos.get(os);
    const status = normalizar(row["STATUS"]);
    const textoCompleto = normalizar(Object.values(row).map(limparValor).join(" "));

    const temDadosPerdidos = textoCompleto.includes("DADOS PERDIDOS") ||
      textoCompleto.includes("DADO PERDIDO") ||
      textoCompleto.includes("PERDIDOS APOS SINCRO") ||
      textoCompleto.includes("PERDIDOS APOS SINCRONIZACAO") ||
      textoCompleto.includes("PERDIDOS APOS A SINCRONIZACAO");

    if (status === "NAO COLETADO SEM JUSTIFICATIVA") {
      grupo.temNaoColetadoSemJustificativa = true;
    }

    if (status === "COLETADO" && temDadosPerdidos) {
      grupo.temColetadoComDadosPerdidos = true;
    }

    if (status === "COLETADO" && !temDadosPerdidos) {
      grupo.temColetadoNormal = true;
    }
  }

  const osSemPlug = [];
  const osPlugParcial = [];

  for (const grupo of grupos.values()) {
    const base = {
      os: grupo.os,
      motorista: mapaMotoristas.get(String(grupo.os)) || ""
    };

      // SEM USO DO PLUG = tem COLETADO com dados perdidos/sincronização
    // + tem NÃO COLETADO SEM JUSTIFICATIVA
    // + NÃO tem nenhum COLETADO normal na mesma O.S.
    if (grupo.temColetadoComDadosPerdidos && grupo.temNaoColetadoSemJustificativa && !grupo.temColetadoNormal) {
      osSemPlug.push(base);
    }

    // PARCIALMENTE NO PLUG = tem pelo menos 1 COLETADO normal
    // + pelo menos 1 COLETADO com dados perdidos/sincronização
    // + pelo menos 1 NÃO COLETADO SEM JUSTIFICATIVA.
    if (grupo.temColetadoNormal && grupo.temColetadoComDadosPerdidos && grupo.temNaoColetadoSemJustificativa) {
      osPlugParcial.push(base);
    }
  }

  return {
    osSemPlug: osSemPlug.sort((a, b) => ordenarNumerosTexto(a.os, b.os)),
    osPlugParcial: osPlugParcial.sort((a, b) => ordenarNumerosTexto(a.os, b.os))
  };
}

function montarItensPrevistosNaoRealizados(revisaoDia) {
  const mapa = new Map();

  for (const row of revisaoDia) {
    const colOS = encontrarColuna(row, ["Nº O.S.", "NÚM. O.S.", "OS", "O.S.", "Nº OS"]);
    if (!colOS) continue;

    const os = limparValor(row[colOS]);
    if (!os) continue;

    if (!mapa.has(os)) {
      mapa.set(os, {
        os,
        previstos: 0,
        naoRealizados: 0,
        itensNaoRealizados: []
      });
    }

    const atual = mapa.get(os);
    atual.previstos += 1;

    const status = normalizar(row["STATUS"]);
    if (status === "NAO COLETADO SEM JUSTIFICATIVA") {
      atual.naoRealizados += 1;
      atual.itensNaoRealizados.push({
        item: limparValor(row["ITEM"]),
        endereco: limparValor(row["ENDEREÇO"]),
        referencia: limparValor(row["REFERÊNCIA"])
      });
    }
  }

  return [...mapa.values()].sort((a, b) => ordenarNumerosTexto(a.os, b.os));
}

function montarRelatorioTexto(dados, dataBR) {
  const linhas = [];

  linhas.push(`INFORMAÇÕES PARA O RELATÓRIO - ${dataBR}`);
  linhas.push("");
  linhas.push("RESUMO DE OCORRÊNCIAS");
  linhas.push(`VEÍCULOS MONITORADOS: ${dados.veiculosMonitorados}`);
  linhas.push(`O.S. DISTRIBUÍDAS: ${dados.osDistribuidas.length}`);
  linhas.push(`O.S. NÃO DISTRIBUÍDAS: ${dados.osNaoDistribuidas.length}`);
  linhas.push(`PARADAS FORA DE ROTA: ${dados.paradasForaRota.length}`);
  linhas.push(`O.S. SEM FOTO DE CAÇAMBA CHEIA: ${dados.osSemFoto.length}`);
  linhas.push(`ITENS PREVISTOS PARA ATENDIMENTO: ${dados.itensPrevistos}`);
  linhas.push(`ITENS NÃO COLETADOS (SEM JUSTIFICATIVA): ${dados.totalNaoSemJust}`);
  linhas.push(`NÃO USARAM PLUG: ${dados.osSemPlug.length}`);
  linhas.push(`O.S. EXECUTADAS PARCIALMENTE NO PLUG: ${dados.osPlugParcial.length}`);
  linhas.push("HORÁRIO DE FECHAMENTO: preencher manualmente");
  linhas.push("");

  linhas.push("O.S. DISTRIBUÍDAS");
  linhas.push(dados.osDistribuidas.length ? dados.osDistribuidas.join("\n") : "Nenhuma O.S. encontrada para essa data.");
  linhas.push("");

  linhas.push("O.S. NÃO DISTRIBUÍDAS");
  linhas.push(dados.osNaoDistribuidas.length ? dados.osNaoDistribuidas.join("\n") : "Nenhuma.");
  linhas.push("");

  linhas.push("O.S. SEM FOTO DE CAÇAMBA CHEIA");
  if (dados.osSemFoto.length) {
    linhas.push("O.S.\tMOTORISTA");
    dados.osSemFoto.forEach(item => linhas.push(`${item.os}\t${item.motorista || "verificar motorista"}`));
  } else {
    linhas.push("Nenhuma O.S. sem foto identificada pela regra.");
  }
  linhas.push("");

  linhas.push("O.S. EXECUTADAS SEM USO DO PLUG");
  if (dados.osSemPlug.length) {
    linhas.push("O.S.\tMOTORISTA");
    dados.osSemPlug.forEach(item => linhas.push(`${item.os}\t${item.motorista || "verificar motorista"}`));
  } else {
    linhas.push("Nenhuma O.S. sem uso do PLUG identificada pela regra.");
  }
  linhas.push("");

  linhas.push("O.S. EXECUTADAS PARCIALMENTE NO PLUG");
  if (dados.osPlugParcial.length) {
    linhas.push("O.S.\tMOTORISTA");
    dados.osPlugParcial.forEach(item => linhas.push(`${item.os}\t${item.motorista || "verificar motorista"}`));
  } else {
    linhas.push("Nenhuma O.S. parcialmente no PLUG identificada pela regra.");
  }
  linhas.push("");

  linhas.push("ITENS PREVISTOS E NÃO REALIZADOS (ROTEIRIZADAS E AVULSAS)");
  linhas.push("O.S.\tITENS PREVISTOS\tNÃO REALIZADOS");
  if (dados.osStats.length) {
    dados.osStats.forEach(item => linhas.push(`${item.os}\t${item.previstos}\t${item.naoRealizados}`));
  } else {
    linhas.push("Nenhuma O.S. encontrada para essa data.");
  }
  linhas.push("");

  linhas.push("DETALHE DOS ITENS NÃO REALIZADOS SEM JUSTIFICATIVA");
  const comNao = dados.osStats.filter(x => x.naoRealizados > 0);
  if (comNao.length) {
    for (const grupo of comNao) {
      linhas.push(`O.S. ${grupo.os}:`);
      grupo.itensNaoRealizados.forEach(item => {
        const partes = [];
        if (item.item) partes.push(`Item ${item.item}`);
        if (item.endereco) partes.push(item.endereco);
        if (item.referencia) partes.push(item.referencia);
        linhas.push(`- ${partes.join(" - ")}`);
      });
    }
  } else {
    linhas.push("Nenhum item não realizado sem justificativa identificado para essa data.");
  }
  linhas.push("");

  linhas.push("DESVIOS");
  if (dados.desvios.length) {
    for (const row of dados.desvios) {
      linhas.push(`O.S. ${limparValor(row["Nº O.S."])} - ${limparValor(row["ENDEREÇO"])} - ${limparValor(row["REFERÊNCIA"])}`);
    }
  } else {
    linhas.push("Nenhum desvio identificado.");
  }
  linhas.push("");

  linhas.push("PARADAS FORA DE ROTA");
  if (dados.paradasForaRota.length) {
    for (const row of dados.paradasForaRota) {
      linhas.push(`O.S. ${limparValor(row["Nº O.S."])} - ${limparValor(row["ENDEREÇO"])} - ${limparValor(row["REFERÊNCIA"])}`);
    }
  } else {
    linhas.push("Nenhuma parada fora de rota identificada.");
  }
  linhas.push("");

  linhas.push("MOTORISTAS / O.S.");
  if (dados.motoristasPorOS.length) {
    dados.motoristasPorOS.forEach(m => linhas.push(`O.S. ${m.os} - ${m.motorista}`));
  } else {
    linhas.push("Motoristas não identificados automaticamente.");
  }
  linhas.push("");

  linhas.push("CONFERÊNCIA DO SISTEMA");
  linhas.push(`Linhas encontradas na aba REVISÃO_VIAGENS para a data: ${dados.debug.revisaoDia}`);
  linhas.push(`Linhas encontradas na aba PESO_DIARIO para a data: ${dados.debug.pesoDia}`);
  linhas.push(`Linhas encontradas na aba PARA_DESVIO para a data: ${dados.debug.paraDesvioDia}`);
  linhas.push("");
  linhas.push("OBS.: A tabela de O.S. sem foto usa a regra: toda O.S. com NÃO COLETADO SEM JUSTIFICATIVA entra como sem foto de caçamba cheia.");
  linhas.push('OBS. 2: Sem uso do PLUG = O.S. com COLETADO + dados perdidos/sincronização e NÃO COLETADO SEM JUSTIFICATIVA, sem nenhum COLETADO normal na mesma O.S.');
  linhas.push('OBS. 3: Parcialmente no PLUG = mesma O.S. com pelo menos 1 COLETADO normal, 1 COLETADO com dados perdidos/sincronização e 1 NÃO COLETADO SEM JUSTIFICATIVA.');

  return linhas.join("\n");
}

function lerAbaInteligente(wb, nomeProcurado) {
  const nome = wb.SheetNames.find(s => normalizar(s).includes(normalizar(nomeProcurado)));
  if (!nome) return [];

  const sheet = wb.Sheets[nome];
  const matriz = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });

  const headerIndex = encontrarLinhaCabecalho(matriz, nomeProcurado);
  if (headerIndex < 0) return [];

  const headers = matriz[headerIndex].map(h => limparCabecalho(h));
  const rows = [];

  for (let i = headerIndex + 1; i < matriz.length; i++) {
    const arr = matriz[i];
    if (!arr || arr.every(v => limparValor(v) === "")) continue;

    const obj = {};
    headers.forEach((h, idx) => {
      if (h) obj[h] = arr[idx] ?? "";
    });

    rows.push(obj);
  }

  return rows;
}

function encontrarLinhaCabecalho(matriz, nomeAba) {
  for (let i = 0; i < Math.min(matriz.length, 20); i++) {
    const textoLinha = matriz[i].map(v => normalizar(v)).join(" | ");

    if (normalizar(nomeAba).includes("REVISAO") &&
        textoLinha.includes("DATA") &&
        (textoLinha.includes("Nº O.S") || textoLinha.includes("NUM. O.S") || textoLinha.includes("NÚM. O.S")) &&
        textoLinha.includes("STATUS")) {
      return i;
    }

    if (normalizar(nomeAba).includes("PESO") &&
        textoLinha.includes("DATA DESCARREGO") &&
        textoLinha.includes("MOTORISTA") &&
        (textoLinha.includes("NÚM. O.S") || textoLinha.includes("NUM. O.S") || textoLinha.includes("Nº O.S"))) {
      return i;
    }

    if (normalizar(nomeAba).includes("PARA_DESVIO") &&
        textoLinha.includes("FILTER") &&
        textoLinha.includes("DATA") &&
        (textoLinha.includes("Nº O.S") || textoLinha.includes("NUM. O.S") || textoLinha.includes("NÚM. O.S"))) {
      return i;
    }

    if (textoLinha.includes("DATA") &&
        (textoLinha.includes("Nº O.S") || textoLinha.includes("NUM. O.S") || textoLinha.includes("NÚM. O.S"))) {
      return i;
    }
  }
  return -1;
}

function filtrarPorData(linhas, colunas, dataBR) {
  if (!linhas.length) return [];
  const col = encontrarColuna(linhas[0], colunas);
  if (!col) return [];
  return linhas.filter(row => normalizarData(row[col]) === dataBR);
}

function extrairUnicos(linhas, colunas) {
  if (!linhas.length) return [];
  const col = encontrarColuna(linhas[0], colunas);
  if (!col) return [];

  const valores = linhas
    .map(row => limparValor(row[col]))
    .filter(v => v !== "" && v !== "-" && v !== "0");

  return [...new Set(valores)];
}

function montarMotoristasPorOS(pesoDia) {
  const lista = [];
  const visto = new Set();

  for (const row of pesoDia) {
    const colOS = encontrarColuna(row, ["NÚM. O.S.", "Nº O.S.", "OS", "O.S."]);
    const colMot = encontrarColuna(row, ["MOTORISTA", "NOME MOTORISTA", "CONDUTOR"]);
    if (!colOS || !colMot) continue;

    const osBruto = limparValor(row[colOS]);
    const motorista = limparValor(row[colMot]);

    if (!osBruto || !motorista) continue;

    const osList = separarOS(osBruto);
    for (const os of osList) {
      const chave = `${os}|${motorista}`;
      if (!visto.has(chave)) {
        visto.add(chave);
        lista.push({ os, motorista });
      }
    }
  }

  return lista.sort((a, b) => ordenarNumerosTexto(a.os, b.os));
}

function separarOS(valor) {
  return String(valor)
    .split(/[\/,;|]+/)
    .map(x => x.trim())
    .filter(Boolean);
}

function encontrarColuna(row, nomesPossiveis) {
  const colunas = Object.keys(row);

  for (const nome of nomesPossiveis) {
    const achada = colunas.find(c => normalizar(c) === normalizar(nome));
    if (achada) return achada;
  }

  for (const nome of nomesPossiveis) {
    const achada = colunas.find(c => normalizar(c).includes(normalizar(nome)));
    if (achada) return achada;
  }

  return null;
}

async function copiar(texto, mensagem) {
  await navigator.clipboard.writeText(texto);
  statusEl.textContent = mensagem;
}

function habilitarBotoes(valor) {
  btnCopiarTudo.disabled = !valor;
  btnCopiarOS.disabled = !valor;
  btnCopiarItens.disabled = !valor;
  btnCopiarSemFoto.disabled = !valor;
  btnCopiarSemPlug.disabled = !valor;
  btnCopiarPlugParcial.disabled = !valor;
  if (btnGerarWord) btnGerarWord.disabled = !valor;
}


function atualizarNumeroRelatorio() {
  // O Nº do relatório fica em branco por padrão, pois cada monitor pode preencher manualmente.
  // A função permanece para compatibilidade com os eventos existentes.
  return;
}

function obterDadosCabecalhoRelatorio() {
  return {
    contrato: limparValor(contratoRelatorio?.value) || "VOLUMOSOS",
    gerente: limparValor(gerenteRelatorio?.value) || "Gestão",
    numero: limparValor(numeroRelatorio?.value),
    encarregado: limparValor(encarregadoRelatorio?.value),
    monitor: limparValor(monitorRelatorio?.value)
  };
}



async function gerarWordRelatorioModelo(dados) {
  if (!window.JSZip) throw new Error("Biblioteca JSZip não carregada.");

  const zip = criarModeloWord();
  const documentPath = "word/document.xml";
  const xmlText = await zip.file(documentPath).async("string");

  const parser = new DOMParser();
  const xml = parser.parseFromString(xmlText, "application/xml");
  const erroXml = xml.querySelector("parsererror");
  if (erroXml) throw new Error("Erro ao abrir XML do Word modelo.");

  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const tables = Array.from(xml.getElementsByTagNameNS(ns, "tbl"));
  const cabecalho = obterDadosCabecalhoRelatorio();

  const tblHeader = tables[0];
  const tblResumo = tables[1];
  const tblOsDistribuidas = tables[2];
  const tblSemPlug = tables[3];
  const tblPlugParcial = tables[4];
  const tblSemFoto = tables[5];
  const tblItens = tables[6];
  // tables[7] = OUTRAS OCORRÊNCIAS, tables[8] = PARADAS FORA DE ROTA com espaço para prints,
  // tables[9] = FOTOS IRREGULARES com espaço para prints. Mantemos sem preenchimento para o monitor colar imagens.

  preencherCabecalho(tblHeader, cabecalho, dados.dataBR);
  preencherResumo(tblResumo, dados);
  preencherOsDistribuidas(tblOsDistribuidas, dados.osDistribuidas, dados.osNaoDistribuidas || []);
  preencherTabelaOsMotorista(tblSemPlug, dados.osSemPlug || [], 10);
  preencherTabelaOsMotorista(tblPlugParcial, dados.osPlugParcial || [], 10);
  preencherTabelaOsMotorista(tblSemFoto, dados.osSemFoto || [], 11);
  preencherTabelaItensModelo(tblItens, dados.osStats || [], 14);

  const serializado = new XMLSerializer().serializeToString(xml);
  zip.file(documentPath, serializado);

  const blob = await zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  baixarBlob(blob, `RELATORIO_DIARIO_MONITORAMENTO_${dados.dataBR.replaceAll("/", "-")}.docx`);
}

function preencherCabecalho(tbl, cabecalho, dataBR) {
  if (!tbl) return;
  const rows = getRows(tbl);
  if (rows[0]) {
    const c = getCells(rows[0]);
    setCellText(c[1], cabecalho.contrato);
    setCellText(c[3], dataBR);
  }
  if (rows[1]) {
    const c = getCells(rows[1]);
    setCellText(c[1], cabecalho.gerente);
    setCellText(c[3], cabecalho.numero);
  }
  if (rows[2]) {
    const c = getCells(rows[2]);
    setCellText(c[1], cabecalho.encarregado);
  }
  if (rows[3]) {
    const c = getCells(rows[3]);
    setCellText(c[1], cabecalho.monitor);
  }
}

function preencherResumo(tbl, dados) {
  if (!tbl) return;
  const valores = [
    dados.veiculosMonitorados,
    dados.osDistribuidas.length,
    (dados.osNaoDistribuidas || []).length,
    dados.paradasForaRota.length,
    dados.osSemFoto.length,
    dados.itensPrevistos,
    dados.totalNaoSemJust,
    dados.osSemPlug.length,
    ""
  ];

  const rows = getRows(tbl);
  for (let i = 0; i < valores.length; i++) {
    const row = rows[i + 1];
    if (!row) continue;
    const cells = getCells(row);
    setCellText(cells[1], valores[i]);
  }
}

function preencherOsDistribuidas(tbl, osDistribuidas, osNaoDistribuidas) {
  if (!tbl) return;
  const total = Math.max(18, osDistribuidas.length, osNaoDistribuidas.length);
  ensureRows(tbl, total + 1, 1);
  const rows = getRows(tbl);

  for (let i = 0; i < total; i++) {
    const cells = getCells(rows[i + 1]);
    setCellText(cells[0], i + 1);
    setCellText(cells[1], osDistribuidas[i] || "");
    setCellText(cells[2], i + 1);
    setCellText(cells[3], osNaoDistribuidas[i] || "");
  }
}

function preencherTabelaOsMotorista(tbl, lista, minimo) {
  if (!tbl) return;
  const total = Math.max(minimo, lista.length);
  ensureRows(tbl, total + 2, 2);
  const rows = getRows(tbl);

  for (let i = 0; i < total; i++) {
    const item = lista[i] || {};
    const cells = getCells(rows[i + 2]);
    setCellText(cells[0], i + 1);
    setCellText(cells[1], item.os || "");
    setCellText(cells[2], item.motorista || "");
  }
}

function preencherTabelaItensModelo(tbl, lista, minimo) {
  if (!tbl) return;
  const total = Math.max(minimo, lista.length);
  ensureRows(tbl, total + 2, 2);
  const rows = getRows(tbl);

  for (let i = 0; i < total; i++) {
    const item = lista[i] || {};
    const cells = getCells(rows[i + 2]);
    setCellText(cells[0], i + 1);
    setCellText(cells[1], item.os || "");
    setCellText(cells[2], item.previstos ?? "");
    setCellText(cells[3], item.naoRealizados ?? "");
  }
}

function getRows(tbl) {
  return Array.from(tbl.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tr"))
    .filter(tr => tr.parentNode === tbl || tr.parentNode?.localName === "tbl");
}

function getCells(row) {
  return Array.from(row.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tc"))
    .filter(tc => tc.parentNode === row || tc.parentNode?.localName === "tr");
}

function ensureRows(tbl, totalRows, templateIndex) {
  const rows = getRows(tbl);
  if (!rows.length) return;
  const templateRow = rows[templateIndex] || rows[rows.length - 1];

  while (getRows(tbl).length < totalRows) {
    const clone = templateRow.cloneNode(true);
    const cells = getCells(clone);
    cells.forEach(cell => setCellText(cell, ""));
    tbl.appendChild(clone);
  }
}

function setCellText(cell, value) {
  if (!cell) return;
  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const texto = String(value ?? "");

  // Mantém as propriedades da célula/tabela do modelo, mas recria o conteúdo
  // preenchido pelo sistema com fonte Arial 11 e alinhamento centralizado.
  const filhos = Array.from(cell.childNodes);
  filhos.forEach(node => {
    if (node.localName !== "tcPr") cell.removeChild(node);
  });

  const paragraph = cell.ownerDocument.createElementNS(ns, "w:p");
  const pPr = cell.ownerDocument.createElementNS(ns, "w:pPr");

  const jc = cell.ownerDocument.createElementNS(ns, "w:jc");
  jc.setAttributeNS(ns, "w:val", "center");

  const spacing = cell.ownerDocument.createElementNS(ns, "w:spacing");
  spacing.setAttributeNS(ns, "w:before", "0");
  spacing.setAttributeNS(ns, "w:after", "0");

  pPr.appendChild(jc);
  pPr.appendChild(spacing);
  paragraph.appendChild(pPr);

  const run = cell.ownerDocument.createElementNS(ns, "w:r");
  const rPr = cell.ownerDocument.createElementNS(ns, "w:rPr");

  const rFonts = cell.ownerDocument.createElementNS(ns, "w:rFonts");
  rFonts.setAttributeNS(ns, "w:ascii", "Arial");
  rFonts.setAttributeNS(ns, "w:hAnsi", "Arial");
  rFonts.setAttributeNS(ns, "w:cs", "Arial");
  rFonts.setAttributeNS(ns, "w:eastAsia", "Arial");

  const sz = cell.ownerDocument.createElementNS(ns, "w:sz");
  sz.setAttributeNS(ns, "w:val", "22");

  const szCs = cell.ownerDocument.createElementNS(ns, "w:szCs");
  szCs.setAttributeNS(ns, "w:val", "22");

  rPr.appendChild(rFonts);
  rPr.appendChild(sz);
  rPr.appendChild(szCs);
  run.appendChild(rPr);

  const t = cell.ownerDocument.createElementNS(ns, "w:t");
  t.setAttribute("xml:space", "preserve");
  t.textContent = texto;
  run.appendChild(t);
  paragraph.appendChild(run);
  cell.appendChild(paragraph);
}


function baixarBlob(blob, nomeArquivo) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nomeArquivo;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function limparCabecalho(valor) {
  return String(valor ?? "").replace(/\s+/g, " ").trim();
}

function limparValor(valor) {
  if (valor instanceof Date && !isNaN(valor)) return dateParaBR(valor);
  return String(valor ?? "").trim();
}

function normalizar(valor) {
  return String(valor ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();
}

function normalizarData(valor) {
  if (!valor) return "";

  if (valor instanceof Date && !isNaN(valor)) return dateParaBR(valor);

  if (typeof valor === "number" && valor > 20000 && valor < 60000) {
    const date = XLSX.SSF.parse_date_code(valor);
    if (date) return `${String(date.d).padStart(2, "0")}/${String(date.m).padStart(2, "0")}/${date.y}`;
  }

  const txt = String(valor).trim();

  const br = txt.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (br) {
    const d = br[1].padStart(2, "0");
    const m = br[2].padStart(2, "0");
    let y = br[3];
    if (y.length === 2) y = "20" + y;
    return `${d}/${m}/${y}`;
  }

  const iso = txt.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) return `${iso[3].padStart(2, "0")}/${iso[2].padStart(2, "0")}/${iso[1]}`;

  return txt;
}

function dateParaBR(date) {
  const d = String(date.getDate()).padStart(2, "0");
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const y = date.getFullYear();
  return `${d}/${m}/${y}`;
}

function isoParaBR(iso) {
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
}

function ordenarNumerosTexto(a, b) {
  const na = Number(String(a).replace(/\D/g, ""));
  const nb = Number(String(b).replace(/\D/g, ""));

  if (Number.isFinite(na) && Number.isFinite(nb) && na !== nb) return na - nb;

  return String(a).localeCompare(String(b), "pt-BR", { numeric: true });
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}
