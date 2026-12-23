// Configuracao do Salesforce Connector.
// Ajuste estes valores para apontar para outro org Salesforce ou outra porta local.
// Depois de editar, tambem ajuste "host_permissions" em manifest.json para os
// mesmos hosts, e recarregue a extensao em chrome://extensions.
const CONFIG = {
  // Host da UI Lightning, usado para localizar a aba ja aberta e autenticada.
  salesforceLightningHost: "beautyholding.lightning.force.com",

  // Host usado para a chamada de Query API e para ler o cookie de sessao.
  // Hipotese de trabalho: mesmo prefixo do host Lightning, dominio My Domain.
  // Se a consulta falhar com SALESFORCE_NOT_AUTHENTICATED mesmo logado,
  // verifique se este e o host correto de API para o seu org.
  salesforceApiHost: "beautyholding.my.salesforce.com",

  apiVersion: "v60.0",

  // Origens autorizadas a enviar mensagens para esta extensao.
  // Precisa bater exatamente (incluindo porta) com a origem da aplicacao local.
  allowedLocalOrigins: [
    "http://localhost:5000",
    "http://127.0.0.1:5000",
  ],

  // A consulta de sincronização de produtos pagina (ver background.js) e
  // pode levar bem mais que os 30s originais em catálogos grandes (~9600
  // produtos = ~20 páginas). 3 minutos cobre isso com folga.
  requestTimeoutMs: 180000,
};

// Origem do próprio app local, usada pelo service worker (background.js)
// para falar direto com o Flask durante "Atualizar tudo" — esse fluxo roda
// inteiro em segundo plano na extensão, então precisa de uma URL fixa (não
// dá pra descobrir isso a partir de "sender.origin", que só existe quando é
// a página chamando a extensão, não o contrário). Derivada de
// allowedLocalOrigins em vez de duplicar o host, pra não correr o risco das
// duas listas saírem de sincronia se alguém editar só uma.
CONFIG.companionAppOrigin =
  CONFIG.allowedLocalOrigins.find((origem) => origem.includes("127.0.0.1")) || CONFIG.allowedLocalOrigins[0];
