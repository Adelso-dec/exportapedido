importScripts("config.js");

function log(...args) {
  console.log("[SF-CONNECTOR]", ...args);
}

async function encontrarAbaSalesforce() {
  const abas = await chrome.tabs.query({
    url: `https://${CONFIG.salesforceLightningHost}/*`,
  });
  return abas.length > 0 ? abas[0] : null;
}

async function obterSessionId() {
  const cookieApi = await chrome.cookies.get({
    url: `https://${CONFIG.salesforceApiHost}`,
    name: "sid",
  });
  if (cookieApi && cookieApi.value) {
    return cookieApi.value;
  }

  const cookieLightning = await chrome.cookies.get({
    url: `https://${CONFIG.salesforceLightningHost}`,
    name: "sid",
  });
  return cookieLightning && cookieLightning.value ? cookieLightning.value : null;
}

function respostaErro(code, message) {
  return { success: false, error: { code, message } };
}

async function executarQuery(soql, signal) {
  log("Procurando aba Salesforce...");
  const aba = await encontrarAbaSalesforce();
  if (!aba) {
    log("Nenhuma aba Salesforce encontrada.");
    return respostaErro(
      "SALESFORCE_TAB_NOT_FOUND",
      "Nenhuma aba Salesforce autenticada foi encontrada. Abra o Salesforce, faça login e deixe a aba aberta."
    );
  }
  log("Aba encontrada:", aba.id);

  const sessionId = await obterSessionId();
  if (!sessionId) {
    log("Sessão não encontrada.");
    return respostaErro(
      "SALESFORCE_NOT_AUTHENTICATED",
      "A aba Salesforce foi encontrada, mas não há sessão ativa. Faça login novamente."
    );
  }

  log("Executando consulta...");

  // A API de Query pagina: cada chamada devolve no máximo um lote de
  // registros (o tamanho do lote cai bastante quando a query tem
  // subqueries, como esta) e informa o total real em "totalSize". É
  // preciso seguir "nextRecordsUrl" até done=true para não truncar
  // silenciosamente o resultado.
  const LIMITE_PAGINAS = 200; // 200 páginas cobre folgadamente qualquer catálogo real; evita loop infinito em caso de resposta malformada.

  let url = `https://${CONFIG.salesforceApiHost}/services/data/${CONFIG.apiVersion}/query?q=${encodeURIComponent(soql)}`;
  let todosOsRegistros = [];
  let totalSize = null;
  let pagina = 0;

  while (url) {
    pagina += 1;
    if (pagina > LIMITE_PAGINAS) {
      log("Limite de páginas excedido:", LIMITE_PAGINAS);
      return respostaErro(
        "SALESFORCE_QUERY_ERROR",
        `Consulta excedeu o limite de ${LIMITE_PAGINAS} páginas ao paginar resultados.`
      );
    }

    let resposta;
    try {
      resposta = await fetch(url, {
        headers: { Authorization: `Bearer ${sessionId}` },
        signal,
      });
    } catch (e) {
      if (e.name === "AbortError") {
        return respostaErro("TIMEOUT", "Tempo limite excedido ao consultar o Salesforce.");
      }
      log("Falha de rede:", e.message);
      return respostaErro("SALESFORCE_QUERY_ERROR", `Falha de rede ao consultar o Salesforce: ${e.message}`);
    }

    if (resposta.status === 401) {
      log("Sessão inválida (401).");
      return respostaErro("SALESFORCE_NOT_AUTHENTICATED", "Sessão Salesforce inválida ou expirada.");
    }

    const corpo = await resposta.json().catch(() => null);

    if (!resposta.ok) {
      const mensagemErro =
        Array.isArray(corpo) && corpo[0] && corpo[0].message
          ? corpo[0].message
          : `Erro HTTP ${resposta.status} ao consultar o Salesforce.`;
      log("Erro na consulta:", mensagemErro);
      return respostaErro("SALESFORCE_QUERY_ERROR", mensagemErro);
    }

    totalSize = corpo.totalSize;
    todosOsRegistros = todosOsRegistros.concat(corpo.records || []);
    log(`Página ${pagina}: +${(corpo.records || []).length} registro(s), acumulado ${todosOsRegistros.length}/${totalSize}.`);

    url = !corpo.done && corpo.nextRecordsUrl
      ? `https://${CONFIG.salesforceApiHost}${corpo.nextRecordsUrl}`
      : null;
  }

  log("Resultado completo:", todosOsRegistros.length, "de", totalSize, "registro(s) em", pagina, "página(s).");
  return {
    success: true,
    totalSize,
    done: true,
    records: todosOsRegistros,
  };
}

function erroDeProtocolo(mensagemOriginal, code, message) {
  return {
    type: mensagemOriginal && mensagemOriginal.type ? `${mensagemOriginal.type}_RESULT` : "SF_ERROR",
    requestId: mensagemOriginal ? mensagemOriginal.requestId ?? null : null,
    success: false,
    error: { code, message },
  };
}

async function tratarStatus(mensagem, sendResponse) {
  const aba = await encontrarAbaSalesforce();
  const sessionId = aba ? await obterSessionId() : null;

  sendResponse({
    type: "SF_STATUS_RESULT",
    requestId: mensagem.requestId,
    success: true,
    connected: Boolean(aba && sessionId),
    tabFound: Boolean(aba),
  });
}

async function tratarQuery(mensagem, sendResponse) {
  if (typeof mensagem.soql !== "string" || !mensagem.soql.trim()) {
    sendResponse(erroDeProtocolo(mensagem, "INVALID_REQUEST", "Campo 'soql' ausente ou vazio."));
    return;
  }

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), CONFIG.requestTimeoutMs);

  const resultado = await executarQuery(mensagem.soql, controller.signal);
  clearTimeout(timer);

  sendResponse({
    type: "SF_QUERY_RESULT",
    requestId: mensagem.requestId,
    ...resultado,
  });
}

// ---- "Atualizar tudo": roda inteiro aqui no service worker ----
// Antes, cada etapa era orquestrada pela página (pedia a query pra extensão,
// depois ela mesma gravava no Flask) — funcionava, mas morria se o usuário
// trocasse de página no meio do processo. Rodando a sequência toda aqui,
// ela sobrevive à navegação: o service worker não faz parte de nenhuma
// aba específica. As páginas só disparam o início (SF_SYNC_ALL_START) e
// consultam o progresso (SF_SYNC_ALL_STATUS) pra mostrar feedback.

const SF_ETAPAS_SINCRONIZACAO_TUDO = [
  { rotulo: "Produtos", campoQuery: "syncQuery", endpoint: "/api/salesforce/sync-products" },
  { rotulo: "Tabela do Cliente", campoQuery: "clientesQuery", endpoint: "/api/salesforce/sync-clients" },
  { rotulo: "Vendedores", campoQuery: "vendedoresQuery", endpoint: "/api/salesforce/sync-sellers" },
  { rotulo: "Condições de Pagamento", campoQuery: "condicoesPagamentoQuery", endpoint: "/api/salesforce/sync-payment-terms" },
];

// Etapa extra, sem relação com o Salesforce: fala direto com o Flask, que
// por sua vez consulta o servidor central de correções (embalagem + de/para
// de código do cliente — ver servidor_correcoes_cliente.py). Só entra na
// sequência de "Atualizar tudo" quando esse servidor estiver configurado em
// Configurações (ver obterCorrecoesCentraisConfigurado) — sem isso, o passo
// falharia sempre pra quem nunca configurou, travando o resto do fluxo.
const ETAPA_CORRECOES_CENTRAIS = {
  rotulo: "Correções centrais",
  endpoint: "/api/sincronizar-correcoes-centrais",
  semConsultaSalesforce: true,
};

function estadoInicialSincronizacaoTudo() {
  return {
    rodando: false,
    passoAtual: null,
    passoIndice: 0,
    totalPassos: SF_ETAPAS_SINCRONIZACAO_TUDO.length,
    resumos: [],
    erro: null,
    concluidoEm: null,
  };
}

let estadoSincronizacaoTudo = estadoInicialSincronizacaoTudo();

// Controller do fetch em andamento no momento (consulta ao Salesforce OU
// gravação no Flask) — guardado aqui pra "SF_SYNC_ALL_CANCEL" conseguir
// abortar o passo atual imediatamente, em vez de só sinalizar e esperar.
let controladorAtual = null;
let cancelamentoSolicitado = false;

function salvarEstadoSincronizacaoTudo() {
  // chrome.storage.session: existe só enquanto o navegador está aberto
  // (não grava em disco) — serve só pra sobreviver a um RESTART do
  // service worker no meio da sincronização, não pra persistência real.
  return chrome.storage.session.set({ sincronizacaoTudo: estadoSincronizacaoTudo }).catch((e) => {
    log("Falha ao persistir estado de 'Atualizar tudo':", e.message);
  });
}

async function restaurarEstadoSincronizacaoTudo() {
  try {
    const dados = await chrome.storage.session.get("sincronizacaoTudo");
    const persistido = dados && dados.sincronizacaoTudo;
    if (!persistido) return;

    if (persistido.rodando) {
      // O worker anterior morreu no meio do processo (ex.: suspenso pelo
      // navegador apesar do keepalive) — sem isso, o próximo status
      // consultado voltaria mostrando um estado "zerado" como se nada
      // tivesse acontecido, em vez de avisar que foi interrompido.
      estadoSincronizacaoTudo = {
        ...persistido,
        rodando: false,
        passoAtual: null,
        erro: "A atualização foi interrompida inesperadamente (a extensão reiniciou no meio do processo). Tente novamente.",
        concluidoEm: Date.now(),
      };
      await salvarEstadoSincronizacaoTudo();
    } else {
      estadoSincronizacaoTudo = persistido;
    }
  } catch (e) {
    log("Falha ao restaurar estado de 'Atualizar tudo':", e.message);
  }
}

restaurarEstadoSincronizacaoTudo();

async function obterConfigApp() {
  const resposta = await fetch(`${CONFIG.companionAppOrigin}/api/salesforce/status`);
  if (!resposta.ok) {
    throw new Error(`Falha ao consultar configuração do app (HTTP ${resposta.status}).`);
  }
  return resposta.json();
}

async function obterCorrecoesCentraisConfigurado() {
  try {
    const resposta = await fetch(`${CONFIG.companionAppOrigin}/api/configuracoes`);
    if (!resposta.ok) return false;
    const config = await resposta.json();
    return Boolean(config.servidorCorrecoesUrl && config.servidorCorrecoesToken);
  } catch (e) {
    return false;
  }
}

function resumoEtapa(etapa, resultadoFlask) {
  if (etapa.semConsultaSalesforce) {
    const embalagem = resultadoFlask.totalCorrecoesEmbalagem || 0;
    const dePara = resultadoFlask.totalDePara || 0;
    return `${embalagem} embalagem(ns), ${dePara} de/para(s)`;
  }
  const totalGravado = Number.isFinite(resultadoFlask.totalLinhasGravadas)
    ? resultadoFlask.totalLinhasGravadas
    : "?";
  return `${totalGravado} linha(s)`;
}

function criarControladorComTimeout(timeoutMs) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  controladorAtual = controller;
  return {
    signal: controller.signal,
    finalizar() {
      clearTimeout(timer);
      if (controladorAtual === controller) controladorAtual = null;
    },
  };
}

function erroDeAbort() {
  return cancelamentoSolicitado
    ? new Error("Atualização cancelada.")
    : new Error("Tempo limite excedido.");
}

async function executarSincronizacaoTudo() {
  if (estadoSincronizacaoTudo.rodando) return;

  cancelamentoSolicitado = false;
  estadoSincronizacaoTudo = estadoInicialSincronizacaoTudo();
  estadoSincronizacaoTudo.rodando = true;
  await salvarEstadoSincronizacaoTudo();

  // Mantém o service worker "ocupado" (chrome.* chamado periodicamente)
  // durante todo o processo, que pode levar minutos num catálogo grande —
  // sem isso o navegador pode suspender o worker entre uma etapa e outra.
  chrome.alarms.create("sf-sync-keepalive", { periodInMinutes: 0.5 });

  try {
    const config = await obterConfigApp();
    if (!config.configured) {
      throw new Error("Integração com Salesforce não configurada — vá em Atualizações e cole o ID da extensão.");
    }

    const correcoesCentraisConfigurado = await obterCorrecoesCentraisConfigurado();
    const etapas = correcoesCentraisConfigurado
      ? [...SF_ETAPAS_SINCRONIZACAO_TUDO, ETAPA_CORRECOES_CENTRAIS]
      : SF_ETAPAS_SINCRONIZACAO_TUDO;
    estadoSincronizacaoTudo.totalPassos = etapas.length;

    for (let i = 0; i < etapas.length; i++) {
      if (cancelamentoSolicitado) throw erroDeAbort();

      const etapa = etapas[i];
      estadoSincronizacaoTudo.passoIndice = i + 1;
      estadoSincronizacaoTudo.passoAtual = etapa.rotulo;
      await salvarEstadoSincronizacaoTudo();

      let corpoGravacao = {};

      if (!etapa.semConsultaSalesforce) {
        const consulta = criarControladorComTimeout(CONFIG.requestTimeoutMs);
        let resultadoQuery;
        try {
          resultadoQuery = await executarQuery(config[etapa.campoQuery], consulta.signal);
        } catch (e) {
          if (e.name === "AbortError") throw erroDeAbort();
          throw e;
        } finally {
          consulta.finalizar();
        }

        if (!resultadoQuery.success) {
          throw new Error(`Falha ao consultar ${etapa.rotulo}: ${resultadoQuery.error.message}`);
        }

        if (cancelamentoSolicitado) throw erroDeAbort();
        corpoGravacao = resultadoQuery;
      }

      const gravacao = criarControladorComTimeout(CONFIG.requestTimeoutMs);
      let resultadoFlask;
      try {
        const respostaFlask = await fetch(`${CONFIG.companionAppOrigin}${etapa.endpoint}`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(corpoGravacao),
          signal: gravacao.signal,
        });
        resultadoFlask = await respostaFlask.json().catch(() => null);
      } catch (e) {
        if (e.name === "AbortError") throw erroDeAbort();
        throw new Error(`Falha de rede ao gravar ${etapa.rotulo} no app local: ${e.message}`);
      } finally {
        gravacao.finalizar();
      }

      if (!resultadoFlask || !resultadoFlask.success) {
        const mensagemErro = (resultadoFlask && resultadoFlask.error && resultadoFlask.error.message) || "erro desconhecido";
        throw new Error(`Falha ao atualizar ${etapa.rotulo}: ${mensagemErro}.`);
      }

      estadoSincronizacaoTudo.resumos.push(`${etapa.rotulo}: ${resumoEtapa(etapa, resultadoFlask)}`);
    }
  } catch (e) {
    log("Falha em 'Atualizar tudo':", e.message);
    estadoSincronizacaoTudo.erro = e.message;
  } finally {
    estadoSincronizacaoTudo.rodando = false;
    estadoSincronizacaoTudo.passoAtual = null;
    estadoSincronizacaoTudo.concluidoEm = Date.now();
    controladorAtual = null;
    cancelamentoSolicitado = false;
    chrome.alarms.clear("sf-sync-keepalive");
    await salvarEstadoSincronizacaoTudo();
  }
}

function respostaEstadoSincronizacaoTudo(mensagem, sendResponse) {
  sendResponse({
    type: "SF_SYNC_ALL_STATUS_RESULT",
    requestId: mensagem.requestId,
    success: true,
    ...estadoSincronizacaoTudo,
  });
}

function tratarSincronizacaoTudoStart(mensagem, sendResponse) {
  if (!estadoSincronizacaoTudo.rodando) {
    // Não aguarda — a resposta volta na hora com "rodando: true" e o
    // processo continua sozinho; quem chamou acompanha via polling de
    // SF_SYNC_ALL_STATUS.
    executarSincronizacaoTudo();
  }
  respostaEstadoSincronizacaoTudo(mensagem, sendResponse);
}

function tratarSincronizacaoTudoCancel(mensagem, sendResponse) {
  if (estadoSincronizacaoTudo.rodando) {
    cancelamentoSolicitado = true;
    if (controladorAtual) controladorAtual.abort();
  }
  respostaEstadoSincronizacaoTudo(mensagem, sendResponse);
}

chrome.runtime.onMessageExternal.addListener((mensagem, sender, sendResponse) => {
  log("Requisição recebida de", sender.origin, "-", mensagem && mensagem.type);

  if (!sender.origin || !CONFIG.allowedLocalOrigins.includes(sender.origin)) {
    log("Origem não autorizada:", sender.origin);
    sendResponse(erroDeProtocolo(mensagem, "INVALID_ORIGIN", "Origem não autorizada a usar esta extensão."));
    return false;
  }

  if (!mensagem || typeof mensagem.type !== "string" || typeof mensagem.requestId !== "string") {
    sendResponse(erroDeProtocolo(mensagem, "INVALID_REQUEST", "Mensagem mal formada (requer 'type' e 'requestId')."));
    return false;
  }

  if (mensagem.type === "SF_STATUS") {
    tratarStatus(mensagem, sendResponse);
    return true;
  }

  if (mensagem.type === "SF_QUERY") {
    tratarQuery(mensagem, sendResponse);
    return true;
  }

  if (mensagem.type === "SF_SYNC_ALL_START") {
    tratarSincronizacaoTudoStart(mensagem, sendResponse);
    return false;
  }

  if (mensagem.type === "SF_SYNC_ALL_STATUS") {
    respostaEstadoSincronizacaoTudo(mensagem, sendResponse);
    return false;
  }

  if (mensagem.type === "SF_SYNC_ALL_CANCEL") {
    tratarSincronizacaoTudoCancel(mensagem, sendResponse);
    return false;
  }

  sendResponse(erroDeProtocolo(mensagem, "INVALID_REQUEST", `Tipo de mensagem desconhecido: ${mensagem.type}`));
  return false;
});

async function atualizarBadge() {
  const aba = await encontrarAbaSalesforce();
  const sessionId = aba ? await obterSessionId() : null;

  if (aba && sessionId) {
    chrome.action.setBadgeBackgroundColor({ color: "#00c65e" });
    chrome.action.setTitle({ title: "Salesforce Connector: conectado" });
  } else if (aba) {
    chrome.action.setBadgeBackgroundColor({ color: "#e0a300" });
    chrome.action.setTitle({ title: "Salesforce Connector: aba encontrada, sessão não confirmada" });
  } else {
    chrome.action.setBadgeBackgroundColor({ color: "#b6335f" });
    chrome.action.setTitle({ title: "Salesforce Connector: nenhuma aba Salesforce encontrada" });
  }
  chrome.action.setBadgeText({ text: "●" });
}

chrome.runtime.onInstalled.addListener(() => {
  log("Extensão iniciada");
  atualizarBadge();
  chrome.alarms.create("atualizar-status", { periodInMinutes: 1 });
});

chrome.runtime.onStartup.addListener(atualizarBadge);
chrome.tabs.onUpdated.addListener(atualizarBadge);
chrome.tabs.onRemoved.addListener(atualizarBadge);
chrome.tabs.onActivated.addListener(atualizarBadge);
chrome.alarms.onAlarm.addListener((alarm) => {
  if (alarm.name === "atualizar-status") {
    atualizarBadge();
  }
  if (alarm.name === "sf-sync-keepalive") {
    // Só precisa existir — qualquer chamada de API da extensão já serve
    // pra sinalizar ao navegador que o service worker ainda está em uso
    // durante um "Atualizar tudo" longo.
    atualizarBadge();
  }
});

// ---- Copiar ID da extensão ao clicar no ícone ----
// Tentativa anterior usava um offscreen document, mas nem
// navigator.clipboard.writeText() nem document.execCommand('copy')
// funcionaram ali — offscreen document não carrega nenhum contexto de gesto
// do usuário, mesmo sendo originado de um clique real. A alternativa que
// funciona de forma confiável: injetar o código na aba que está ativa no
// momento do clique (via activeTab, permissão concedida automaticamente
// pelo próprio clique no ícone) — essa aba tem foco de verdade.

function copiarTextoNaAbaAtiva(texto) {
  // Executa no contexto da página (aba ativa), não no service worker.
  function viaExecCommand() {
    const textarea = document.createElement("textarea");
    textarea.value = texto;
    textarea.style.position = "fixed";
    textarea.style.top = "0";
    textarea.style.left = "0";
    textarea.style.opacity = "0";
    document.body.appendChild(textarea);
    textarea.focus();
    textarea.select();
    let sucesso = false;
    try {
      sucesso = document.execCommand("copy");
    } finally {
      document.body.removeChild(textarea);
    }
    return sucesso;
  }

  if (navigator.clipboard && navigator.clipboard.writeText) {
    return navigator.clipboard.writeText(texto).then(
      () => true,
      () => viaExecCommand()
    );
  }
  return Promise.resolve(viaExecCommand());
}

function mostrarFeedbackBadge(texto, cor) {
  chrome.action.setBadgeText({ text: texto });
  chrome.action.setBadgeBackgroundColor({ color: cor });
  setTimeout(atualizarBadge, 1500);
}

async function copiarIdDaExtensao(aba) {
  try {
    if (!aba || !aba.id) {
      throw new Error("Nenhuma aba ativa encontrada para copiar o ID.");
    }

    const [{ result }] = await chrome.scripting.executeScript({
      target: { tabId: aba.id },
      func: copiarTextoNaAbaAtiva,
      args: [chrome.runtime.id],
    });

    if (result) {
      log("ID da extensão copiado para a área de transferência.");
      mostrarFeedbackBadge("✓", "#00c65e");
    } else {
      log("Falha ao copiar ID da extensão: navegador recusou a cópia.");
      mostrarFeedbackBadge("✗", "#b6335f");
    }
  } catch (e) {
    log("Falha ao copiar ID da extensão:", e.message);
    mostrarFeedbackBadge("✗", "#b6335f");
  }
}

// onClicked só dispara porque a extensão não tem default_popup no manifest.
chrome.action.onClicked.addListener((aba) => {
  copiarIdDaExtensao(aba);
});
