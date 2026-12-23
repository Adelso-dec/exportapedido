# Salesforce Connector (POC — Fase 1)

Extensão-ponte (Manifest V3) entre a aplicação local "Exportador de Pedidos" e uma aba do Salesforce já aberta e autenticada no navegador.

Não tem regra de negócio: recebe um comando, localiza a aba Salesforce, executa a consulta usando a sessão já autenticada, devolve o resultado. Nada é armazenado em disco pela extensão.

## O que esta fase prova

Que é possível: aplicação local → extensão → aba Salesforce autenticada → extensão → aplicação local, sem OAuth, sem tela de login própria, sem armazenar credenciais.

**Decisão consciente registrada aqui:** para executar SOQL real (com subqueries/join, como a consulta de produtos usada em produção), a única forma tecnicamente viável sem acesso admin ao org e sem OAuth é ler o Session ID já existente (via `chrome.cookies`, API oficial de extensão — não `document.cookie`, que nem teria acesso, pois o cookie é `HttpOnly`) e usá-lo como Bearer token numa única chamada ao endpoint oficial de Query REST do Salesforce. É o mesmo mecanismo usado pela extensão amplamente adotada "Salesforce Inspector". Isso foi aceito explicitamente para este projeto após análise das alternativas (leitura de tela / endpoint Apex customizado), ambas descartadas por não caberem nos requisitos (sem join real / sem acesso de deploy no org).

## Como funciona (resumo técnico)

1. `chrome.tabs.query` localiza uma aba aberta em `salesforceLightningHost` (configurado em `config.js`).
2. `chrome.cookies.get` lê o Session ID (`sid`) já existente para `salesforceApiHost`.
3. A extensão chama uma única vez `/services/data/<versão>/query`, autenticando com esse Session ID como Bearer token.
4. O Session ID fica só em memória do service worker durante essa chamada; nunca é gravado em `chrome.storage`, nunca é logado.

## Instalação (modo desenvolvedor)

1. Abra `chrome://extensions` (ou `edge://extensions`).
2. Ative "Modo do desenvolvedor".
3. "Carregar sem compactação" (Load unpacked) → selecione esta pasta (`salesforce_connector/`).
4. Clique no ícone da extensão na barra de ferramentas — o ID é copiado automaticamente para a área de transferência (veja "Copiar ID da extensão" abaixo). Se preferir, também dá pra copiar manualmente do card em `chrome://extensions`.

## Configuração

Edite `config.js`:
- `salesforceLightningHost` / `salesforceApiHost`: domínio do seu org.
- `allowedLocalOrigins`: origem(ns) exata(s) da aplicação local, incluindo porta.

Se trocar de org, ajuste também `host_permissions` em `manifest.json` para os mesmos hosts. Depois de editar qualquer arquivo, recarregue a extensão em `chrome://extensions` (ícone de recarregar no card).

## Testar (Fase 1 — POC)

1. Abra o Salesforce normalmente numa aba, faça login, deixe a aba aberta.
2. Sirva `test-poc.html` num servidor local na mesma origem configurada em `allowedLocalOrigins`. Dentro desta pasta:
   ```powershell
   python -m http.server 5000
   ```
   e abra `http://localhost:5000/test-poc.html`.
3. Cole o ID da extensão no campo indicado.
4. Clique em "Testar conexão" — deve retornar `{"connected": true, "tabFound": true}` se a aba estiver logada.
5. Clique em "Testar consulta de produtos" — deve retornar os registros de `SELECT Id, Name FROM Product2 LIMIT 10`.

## LED de status

O ícone da extensão mostra uma bolinha colorida (badge), atualizada a cada evento de aba e a cada 1 minuto:
- **verde**: aba encontrada e sessão confirmada.
- **amarelo**: aba encontrada, sessão não confirmada.
- **vermelho**: nenhuma aba Salesforce encontrada.

## Copiar ID da extensão

A extensão não tem popup (de propósito — só o LED). Clicar no ícone da barra de ferramentas copia o `chrome.runtime.id` para a área de transferência automaticamente.

Implementação: injeta um script na aba que está ativa no momento do clique (`activeTab`, permissão concedida automaticamente pelo próprio clique — sem precisar de acesso amplo a nenhum site). Só essa aba tem foco de verdade, necessário para a Clipboard API funcionar. A primeira tentativa foi um "offscreen document" (a forma normalmente recomendada para acesso à Clipboard API a partir de um service worker MV3), mas nem `navigator.clipboard.writeText()` nem `document.execCommand('copy')` funcionaram ali — offscreen document não carrega contexto de gesto do usuário, mesmo originado de um clique real.

O badge pisca "✓" (sucesso, verde) ou "✗" (falha, vermelho) por 1,5s e volta ao LED de status normal em seguida. Se o clique acontecer numa aba especial onde a extensão não pode injetar script (ex.: `chrome://extensions`, a própria Web Store), a cópia falha com "✗" — troque para uma aba comum e clique de novo. O ID copiado é sempre o mesmo enquanto a extensão não for removida e recarregada com um `manifest.json` diferente (sem `"key"` fixo, o ID depende do caminho da pasta — veja observação abaixo).

## Protocolo de mensagens

```jsonc
// Requisição
{ "type": "SF_QUERY", "requestId": "uuid", "soql": "SELECT Id, Name FROM Product2 LIMIT 10" }

// Resposta (sucesso)
{ "type": "SF_QUERY_RESULT", "requestId": "uuid", "success": true, "totalSize": 10, "done": true, "records": [...] }

// Resposta (erro)
{ "type": "SF_QUERY_RESULT", "requestId": "uuid", "success": false, "error": { "code": "...", "message": "..." } }
```

`SF_STATUS` (sem `soql`) devolve `SF_STATUS_RESULT` com `{ connected, tabFound }`.

## Erros esperados

| Código | Significado |
|---|---|
| `SALESFORCE_TAB_NOT_FOUND` | Nenhuma aba aberta no host configurado. |
| `SALESFORCE_NOT_AUTHENTICATED` | Aba encontrada, mas sem sessão válida (cookie ausente ou API retornou 401). |
| `SALESFORCE_QUERY_ERROR` | Erro retornado pela API do Salesforce (ex. erro de sintaxe SOQL). |
| `TIMEOUT` | Consulta excedeu o tempo limite configurado (`requestTimeoutMs`, 3 min por padrão — cobre a paginação de catálogos grandes). |
| `INVALID_ORIGIN` | Mensagem recebida de uma origem não listada em `allowedLocalOrigins`. |
| `INVALID_REQUEST` | Mensagem mal formada (faltando `type`/`requestId`/`soql`, ou tipo desconhecido). |
| `CONNECTOR_NOT_INSTALLED` | Detectado no lado da página: `chrome.runtime.sendMessage` não respondeu (extensão não instalada, ID errado, ou origem não permitida pelo manifest). |

## Limitações conhecidas desta fase

- `salesforceApiHost` é uma hipótese (`<org>.my.salesforce.com`) — pode precisar de ajuste conforme a configuração de My Domain do seu org. Se a primeira consulta falhar com `SALESFORCE_NOT_AUTHENTICATED` mesmo logado na aba, esse é o primeiro lugar a checar.
- Paginação: implementada seguindo `nextRecordsUrl` até `done: true`, com um teto de 200 páginas (proteção contra loop infinito em resposta malformada). O `totalSize` da API já é o total real (não o tamanho da página), independente de paginação.
- Copiar o ID facilita colar, mas ainda é manual colar em `test-poc.html`/`salesforce/config.py` — não há hoje um jeito de a página local descobrir o ID sozinha (o navegador não expõe isso a páginas comuns, por design/privacidade).
- Sem testes automatizados nesta fase — o JS da extensão não roda no `pytest`; cobertura de protocolo fica para quando a integração Flask existir.
