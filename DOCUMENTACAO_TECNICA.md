# Documentacao tecnica - Exportador de pedidos

## 1. Objetivo

A aplicacao converte pedidos recebidos por e-mail ou PDF em arquivos Excel compativeis com o layout de importacao de pedidos. Os arquivos aceitos sao `.eml`, `.msg` e `.pdf`.

O sistema tambem valida os produtos do pedido contra um cadastro local SQLite, identifica situacoes de falta e separa esses itens da planilha principal.

## 2. Arquitetura

- `web_app.py`: aplicacao Flask e endpoint de exportacao via navegador.
- `app.py`: processamento em lote dos arquivos encontrados na pasta `Pedido/`.
- `pedido_parser.py`: leitura do HTML do e-mail, extracao dos dados e geracao das planilhas Excel.
- `produtos_db.py`: importacao do cadastro, relacionamento cliente/tabela de preco e resolucao dos produtos.
- `produtos.db`: banco SQLite local com produtos, estoque, status e precos.
- `templates/`: paginas HTML da aplicacao.
- `tests/`: testes automatizados com pytest.

## 3. Entrada do pedido

Para cada e-mail, o parser extrai:

- numero do pedido;
- CNPJ do cliente;
- codigo ou referencia do produto (`Ref:`, alfanumerica, usada para montar a coluna `Produto`);
- codigo Acrus do produto (coluna "Produto" da tabela de itens do e-mail, numerico);
- EAN, quando disponivel;
- quantidade solicitada, calculada por `Emb x Qtde`.

A referencia (`Ref:`) as vezes vem do e-mail ja com um prefixo de filial de 4 digitos (ex.: `0503-ME0005467`), diferente do prefixo fixo `0502-` usado para montar a coluna `Produto`. Esse prefixo de 4 digitos, quando presente, e removido antes de montar `Produto`, para evitar codigos duplicados como `0502-0503-ME0005467`.

Depois dessa remocao, a referencia passa por `normalizar_referencia` (`pedido_parser.py`), que corrige um erro de digitacao/OCR ja observado em pedidos reais — o padrao do codigo e sempre `ME` seguido de digitos, nunca outra letra:

- a letra `O` no lugar do digito `0` (ex.: `MEO761829` -> `ME0761829`) — como `ME` e o unico trecho alfabetico valido, qualquer `O` fora dele so pode ser um `0` mal transcrito.

Uma referencia que chega sem o prefixo `ME` (ex.: `112939`, ou `23432` apos a remocao do prefixo de filial) NAO tem o prefixo adicionado automaticamente — nao ha garantia de que o codigo pretendido seja esse, e arriscar um prefixo poderia resolver o item contra o produto errado. Essas referencias (e qualquer outra que nao se encaixe no caso do `O`/`0`) sao mantidas sem alteracao: a busca no cadastro (secao 4) nao encontra correspondencia, o item fica "nao encontrado" e a linha e pintada em vermelho na planilha (secao 5.3) — a normalizacao so corrige quando tem certeza do problema, nunca tenta adivinhar.

O EAN eventualmente lido do e-mail (campo `ean` do item) e so um dado de diagnostico — por decisao de negocio, nunca e usado para localizar o produto no cadastro (ver secao 4), porque o EAN que vem no pedido nao e confiavel. A Ref normalizada e sempre a unica fonte do codigo do produto.

O numero do pedido e o CNPJ sao obtidos do texto do e-mail. Quando nao sao encontrados, o sistema usa `SEM_NUMERO` ou `SEM_CNPJ`.

O texto do e-mail traz DOIS CNPJs: o do cliente (bloco "DADOS DA EMPRESA", logo no inicio) e o do fornecedor que esta enviando o pedido (bloco que comeca com "Fornecedor:", mais adiante) — nessa ordem, confirmado nos `.msg` reais usados como fixture (mesmo problema ja tratado no caminho PDF — ver 3.1 — so que invertido: la o fornecedor vem ANTES, aqui vem DEPOIS). `extrair_cnpj` so considera ocorrencias de "CNPJ" que vêm ANTES do marcador "Fornecedor:" no texto; sem esse marcador (template diferente), cai no comportamento de sempre — a primeira ocorrencia de "CNPJ" no texto inteiro.

### 3.1 Entrada por PDF ("Pedido de Compras" — relatorio Consinco)

Um `.pdf` nesse formato (gerado pelo relatorio `RelPedSuprim.QRP` do ERP Consinco) e tratado de forma diferente do e-mail: **um unico arquivo pode conter varios pedidos**, um por filial do cliente, cada um ocupando 1-2 paginas (a 2a pagina, quando existe, e so a continuacao da lista de titulos financeiros em aberto, sem itens). `extrair_itens_de_pdf` (`pedido_parser.py`) devolve uma lista de pedidos, nao um so — `parsear_arquivo_pedido` unifica isso com o `.eml`/`.msg` (que sempre devolve 1) atraves de uma chave `"pedidos"` sempre em lista.

O PDF nao tem linhas de grade na tabela de itens (`extract_table()` do pdfplumber nao encontra nada) — a extracao e toda via `extract_text()` + regex, nao deteccao de tabela.

Posicoes usadas (regra de negocio confirmada pelo usuario, nao deducao):

- **numero do pedido**: canto superior direito ("PEDIDO DE COMPRAS NNNNN/L") — o sufixo de letra (`/L`, `/M`, ...) e descartado;
- **CNPJ do cliente**: bloco "Dados para Faturamento" — o CNPJ do Fornecedor aparece antes, na mesma linha do cabecalho, e NAO e o cliente;
- **codigo do produto**: o texto depois de "REF:" na descricao do item (pode cair na linha seguinte quando a descricao quebra — a referencia e o bloco numerico da linha sao casados por ordem de aparicao, nao por posicao fixa um em relacao ao outro);
- **quantidade exportada**: `Emb` (unidades por caixa, numero na frente do tipo de embalagem — `CX`, `UN`, `CT`, `DZ` ou `FD`) `x` `Quantidade` do PDF (numero de caixas pedidas) — ex.: `CX 6` com `Quantidade` do PDF `2,00` = 2 caixas de 6 unidades = **12** unidades exportadas. Corrigido na v1.8.4: antes a coluna "Quantidade" do PDF era ignorada (quantidade = so `Emb`), o que dava a quantidade errada sempre que essa coluna nao era `1` — confirmado com dados reais (`quantidade x preco_pedido` so bate com o `Valor Item` do PDF usando as duas colunas multiplicadas; usando so `Emb`, a conta nao fechava sempre que `Quantidade` do PDF era diferente de 1);
- **preco unitario exportado**: "Valor Unitario" do PDF e o preco da CAIXA/embalagem inteira (confirmado: `Valor Unitario x Quantidade(caixas) = Valor Item`), nao da unidade individual — por isso e dividido so pelo numero da coluna "Emb" (nao pela quantidade total ja multiplicada) antes de virar `preco_pedido`, pra ficar na mesma unidade (preco por unidade individual) que o cadastro usa na regra de divergencia de preco (secao 5.5).

`RE_PDF_BLOCO_NUMERICO` (`pedido_parser.py`) reconhece o bloco numerico da linha so quando o tipo de embalagem e um dos conhecidos (`CX`, `UN`, `CT`, `DZ`, `FD` — mesmo vocabulario das embalagens do cadastro, secao 4.1). Isso importa mais do que parece: a referencia e o bloco numerico de cada item sao casados por ORDEM de aparicao no texto (ver item acima), nao por posicao fixa um em relacao ao outro — se o tipo de embalagem de UM item nao for reconhecido, o bloco numerico dele simplesmente nao casa, e a partir dali toda referencia subsequente na mesma secao fica pareada com o bloco numerico ERRADO (do item seguinte), um desalinhamento silencioso que so vira erro explicito ("nao foi possivel casar as referencias... X referencia(s) contra Y linha(s)") quando a contagem total tambem acaba ficando diferente — quando a contagem coincide (ex.: outro item da mesma secao tambem perde seu par, cancelando a diferenca), o pedido processa sem erro nenhum com dados trocados entre itens.

O EAN nao existe nesse formato de PDF — os itens saem sempre com `ean=""`, sem impacto (ja nao e usado pra resolucao, ver secao 4). O "Cod. Acrus" tambem nao e extraido do PDF (fica em branco na planilha de faltas) — e so um dado de referencia, nao usado em nenhuma regra de negocio.

## 4. Cadastro utilizado na validacao

O cadastro de produtos e importado por meio da pagina `/atualizacoes` (planilha manual ou sincronizacao com o Salesforce) e deve conter, entre outros, os seguintes campos:

- `ID Externo`: codigo usado pelo pedido;
- `EAN`: identificador alternativo;
- `Nome do Produto`: descricao usada na planilha de faltas;
- `Tabela de Preco`;
- `Preco Unitario`;
- `Qtd. em Estoque`;
- `Ativo`.

A relacao CNPJ e tabela de preco tambem e importada. O produto e procurado nesta ordem:

1. `ID Externo` (Ref normalizada — ver secao 3) junto com a tabela de preco do cliente;
2. `ID Externo` em qualquer tabela, como fallback (`ORDER BY tabela_preco` so pra ser deterministico — se o mesmo `ID Externo` existir em mais de uma tabela de preco e o cliente nao tiver tabela conhecida, sempre escolhe a mesma linha entre execucoes, nunca uma arbitraria dependente da ordem interna do SQLite).

O EAN do e-mail NAO entra nessa busca (decisao de negocio — ver secao 3): e um dado nao confiavel, e usa-lo como fallback já causou pedidos resolvidos contra o produto errado. A unica fonte do codigo do produto e a Ref.

A resolucao retorna uma entrada alinhada para cada item do pedido, contendo:

- produto encontrado ou nao;
- status ativo/inativo;
- estoque disponivel;
- descricao do produto;
- preco unitario;
- `id_externo`: o codigo exato do cadastro que bateu com a Ref, quando encontrado. Quem gera a planilha principal (`web_app.py`/`app.py`) sobrescreve `item["produto"]` com esse valor antes de montar a linha — a planilha nunca exporta o texto bruto da Ref quando a resolucao deu certo, so quando o produto nao e encontrado (caso em que nao ha o que sobrescrever).

O processamento web recusa o pedido quando o cadastro de produtos nunca foi importado ou esta vencido. O limite atual e de 4 horas desde a ultima importacao.

A data de "ultima importacao" (usada nessa checagem) so e atualizada quando pelo menos uma linha foi de fato gravada (`importar_produtos`/`importar_produtos_normalizados`) — uma planilha vazia, com as colunas trocadas, ou uma SOQL customizada que devolve zero registros NAO marca o cadastro como "recem-atualizado"; sem essa checagem, um problema desses ficaria mascarado pelo gate de validade enquanto ninguem notasse manualmente.

### 4.1 Embalagens (tipos de empacotamento) de cada produto

Alem da tabela `produtos` (que guarda uma unica `embalagem`/`qtd_embalagem` "principal" por produto/tabela de preco — a usada no cadastro em si), existe `produtos_embalagens (id_externo, tipo_embalagem, fator_conversao, atualizado_em)`, chave primaria `(id_externo, tipo_embalagem)`: um produto pode vender em varios tipos de empacotamento ao mesmo tempo (`CT`, `CX`, `UN`, `DZ`...), cada um com seu proprio fator de conversao (quantas unidades — `UN` — cabem naquele tipo). Usada pela regra de conversao de Emb/Quantidade na planilha de Pedido (secao 5.8).

Alimentada pela sincronizacao com o Salesforce (botao "Atualizar Produtos" em `/atualizacoes`, mesmo clique que atualiza `produtos`): `salesforce/sync.py::transformar_embalagens_produtos` achata TODAS as unidades de medida (`cgcloud__Units_of_Measure__r`) de cada produto, nao so a preferida usada em `transformar_produtos`. `produtos_db.importar_embalagens_produtos` faz upsert; `produtos_db.listar_embalagens(id_externo)` devolve as embalagens de um produto ordenadas pelo fator de conversao (a menor primeiro), e `resolver_itens_com_detalhes` ja inclui essa lista no resultado de cada item (campo `"embalagens"`), pronta pra `escolher_embalagem_exportacao` (secao 5.8) usar sem consulta extra.

A SOQL de produtos (`QUERY_PRODUTOS_SINCRONIZACAO`) traz **todas** as unidades de medida de cada produto (sem filtro de `cgcloud__Unit_Type__c`) — precisa trazer todas porque um produto pode so vender em `DZ`, so em `CX`, ou em varias ao mesmo tempo, e nao ha como saber de antemao qual filtrar. Entre elas, a escolhida como `embalagem`/`qtd_embalagem` "principal" (`produtos`, usada so para exibicao no cadastro) prefere `UN` quando existir (`salesforce/sync.py::_unidade_preferida`) — e a decisao de negocio de que o pedido do cliente e sempre em unidade, entao `UN` e o dado mais relevante quando so cabe um valor; sem `UN` entre as opcoes, cai pra primeira que vier (a ordem das unidades na subquery do Salesforce nao e confiavel/consistente entre produtos).

### 4.2 Correcao manual de anomalias de embalagem (`/cadastro/embalagens`)

O fator de conversao que o Salesforce sincroniza pode estar errado na origem (ex.: um produto com `DZ` cadastrado com fator `1` em vez de `12`) — isso muda o resultado de `escolher_embalagem_exportacao` (5.8) de forma silenciosa, ja que o calculo confia no cadastro. A pagina `/cadastro/embalagens` permite corrigir isso manualmente, por produto (busca por Ref OU por EAN).

Mecanismo (`produtos_db.py`):

- `produtos_embalagens_correcoes (id_externo, tipo_embalagem, fator_conversao, atualizado_em)`, mesma chave primaria de `produtos_embalagens` — guarda SO as correcoes manuais, numa tabela separada da sincronizada;
- o valor EFETIVO de cada embalagem (usado por `escolher_embalagem_exportacao`, via `listar_embalagens`/`resolver_itens_com_detalhes`) e a correcao manual quando ela existir, senao o valor sincronizado (`_embalagens_mescladas`). Como `importar_embalagens_produtos` (sincronizacao) so escreve em `produtos_embalagens`, nunca em `produtos_embalagens_correcoes`, uma correcao manual **nunca e apagada por uma sincronizacao futura** — sobrevive indefinidamente, ate ser removida manualmente (`remover_correcao_embalagem`) ou substituida por outra correcao;
- tambem serve pra cadastrar um tipo de embalagem que o Salesforce nunca trouxe (correcao sem contrapartida sincronizada) — `salvar_correcao_embalagem` nao exige que o tipo ja exista em `produtos_embalagens`;
- `listar_embalagens_detalhadas(id_externo)` devolve as duas faces (sincronizado e corrigido) lado a lado, mais o efetivo — e o que a tela mostra pra deixar visivel o que veio do Salesforce versus o que foi ajustado a mao; `buscar_produto_embalagens(busca)` empacota isso junto com o nome do produto (so para confirmacao visual de que a busca achou o produto certo — a correcao pode ser salva mesmo que o produto nao esteja no cadastro ainda).
- `buscar_produto_embalagens(busca)` aceita Ref (`id_externo`) OU EAN — tenta Ref primeiro, cai pra `produtos.ean` se nao achar. **Nao e o mesmo caso** da secao 3 (resolucao de itens de pedido, onde o EAN do e-mail nunca e usado por nao ser confiavel): aqui e uma busca manual deliberada de quem esta corrigindo o cadastro, nao um fallback automatico sobre dado de terceiro. Quando encontrado por EAN, a resposta devolve o `id_externo` CANONICO (nunca o EAN digitado) — e esse valor que a tela usa pra gravar/remover a correcao (nunca o texto cru digitado na busca), senao uma correcao feita apos buscar por EAN gravaria errado, com o EAN como se fosse a Ref.

Rotas (`web_app.py`): `GET /api/embalagens/<busca>` (busca por Ref ou EAN), `POST /api/embalagens/correcao` (salva/atualiza — `{id_externo, tipo_embalagem, fator_conversao}`, erro 400 com mensagem amigavel se o fator nao for valido/positivo), `POST /api/embalagens/correcao/remover` (reverte pro valor sincronizado — `{id_externo, tipo_embalagem}`). A pagina em si (`templates/embalagens.html`) tem um link propio no menu, ao lado de "Atualizacoes".

### 4.2.1 De/para: codigo do cliente <-> produto (mesma pagina `/cadastro/embalagens`)

Caso real que motivou essa funcionalidade: um PDF "Pedido de Compras" (ver secao 6) trouxe itens sem referencia reconhecivel (nem "ME" + digitos, nem nenhuma) — esses itens vao pra Critica como "nao encontrado" (vermelho) pra sempre, sem nenhum jeito de corrigir manualmente alem de reeditar o pedido. A pagina de Embalagens ganhou uma segunda secao pra resolver isso: um de/para entre o codigo que o CLIENTE usa no proprio pedido pra aquele produto (coluna "Produto" da tabela do e-mail, ou "Seq"/"Seq Produtos a Receber" do PDF — ver `codigo_acrus` abaixo) e a Ref do nosso cadastro.

Mecanismo (`produtos_db.py`):

- `produtos_de_para_cliente (cnpj_cliente, codigo_cliente, id_externo, atualizado_em)`, chave primaria `(cnpj_cliente, codigo_cliente)` — cada CLIENTE numera do seu proprio jeito (confirmado com o usuario: o mesmo codigo pode significar produtos diferentes pra clientes diferentes), entao a chave precisa incluir o CNPJ, nao so o codigo;
- `salvar_de_para_cliente(cnpj_cliente, codigo_cliente, id_externo)` / `remover_de_para_cliente(cnpj_cliente, codigo_cliente)` / `listar_de_para_cliente()` (pra tela de gestao, junta o nome do produto e, quando disponivel, a razao social do cliente a partir do pedido mais recente processado desse CNPJ em `pedidos_historico` — so pra conferencia visual, nenhuma das duas colunas influencia a resolucao). Mesmo padrao de `salvar_correcao_embalagem`: o `id_externo` gravado e sempre o resolvido por uma busca (Ref ou EAN, reusando `buscar_produto_embalagens`), nunca um texto livre digitado — evita gravar um de/para pra uma Ref com erro de digitacao;
- **decisao de negocio confirmada com o usuario**: quando existe um de/para pra `(cnpj_cliente, codigo_acrus do item)`, ele tem prioridade ABSOLUTA sobre a referencia extraida do e-mail/PDF — mesmo que essa referencia tambem resolva (pra um produto igual ou diferente). `resolver_itens_com_detalhes` checa o de/para ANTES da ordem de busca normal (Ref+tabela -> Ref em qualquer tabela) e, se achar, substitui o `produto` do item pelo `id_externo` mapeado antes de seguir pra essa mesma ordem de busca (preserva o restante da logica, inclusive a preferencia pela tabela de preco do cliente).
- `codigo_acrus`: ja existia no item extraido do e-mail (`pedido_parser.extrair_itens_do_email`, coluna "Produto" da tabela HTML — so exibido na Critica, nunca usado em regra de negocio antes disso), mas NUNCA era extraido do PDF (`extrair_itens_de_pdf` sempre gravava `""`). Passou a ser extraido tambem do PDF: fica colado no inicio da descricao do item, na MESMA linha onde comeca o bloco numerico "`CX <emb> <qtde> <valor unit.> <valor item>`" (ver `_codigos_cliente_por_item_pdf`) — diferente da referencia (`_referencias_por_item_pdf`), que pode cair antes OU depois do bloco numerico dependendo de onde a descricao quebra de linha.

Rotas (`web_app.py`): `GET /api/de-para-cliente` (lista todos), `POST /api/de-para-cliente` (salva/atualiza — `{cnpj_cliente, codigo_cliente, id_externo}`, erro 400 com mensagem amigavel se faltar algum campo), `POST /api/de-para-cliente/remover` (`{cnpj_cliente, codigo_cliente}`).

### 4.3 Paginas de cadastro/configuracao (`/atualizacoes` e `/config`)

A antiga pagina unica `/cadastro` foi dividida em duas, por clareza (cada
uma reune o que o usuario realmente procura ali, em vez de misturar acao
de sincronizacao com configuracao de conector):

- `/atualizacoes` (`templates/atualizacoes.html`) — um card por entidade
  (Produtos, Clientes -> Tabela de Preco, Vendedores, Condicoes de
  Pagamento), cada um com as formas disponiveis de atualizar aquela
  entidade lado a lado: upload de planilha (so Produtos/Clientes tem) e
  botao "Atualizar via Salesforce" (todas as quatro). O botao flutuante
  global "Atualizar tudo" (presente em toda pagina, ver `_header.html`)
  roda as quatro sincronizacoes em sequencia dentro do service worker da
  extensao do navegador — sobrevive a navegacao entre paginas.
- `/config` (`templates/cadastro.html`) — ID da extensao do navegador
  (Salesforce Connector), diagnostico avancado (testar conexao, testar
  consulta, editar as 4 consultas SOQL de sincronizacao) e Configuracoes
  gerais (checkbox "Permitir misturar empresas diferentes no mesmo
  lote").

A funcao Flask por tras de `/config` continua se chamando `cadastro` por
compatibilidade com o `request.endpoint` usado para destacar o link ativo
no menu — o nome da rota e da pagina mudaram, a funcao Python nao.

### 4.4 Pagina de Ajuda (`/ajuda`)

Ultimo item do menu (depois de "Configuracoes"). Pagina estatica
(`templates/ajuda.html`, rota `web_app.py::ajuda`) com texto de ajuda pro
usuario final, em linguagem simples — nao tem nenhuma logica nem chamada
de API, so explica em linguagem direta o que o sistema faz, o passo a
passo de gerar um pedido, o que cada pagina do menu faz, os motivos mais
comuns de um item cair na Critica, e uma lista curta de perguntas
frequentes. Pensada pra responder o usuario final sem precisar recorrer a
esta documentacao tecnica (que e pro desenvolvedor, nao pro usuario).

#### Aviso de "cadastro desatualizado" some sozinho

Em `/` (`index.html`), o banner vermelho de "Cadastro de produtos
desatualizado" (ver secao 4.1) e renderizado uma unica vez, no carregamento
da pagina — sem nenhum mecanismo a mais, ele ficaria na tela ate um F5
manual, mesmo que o cadastro seja atualizado (por qualquer via) enquanto o
usuario ainda esta naquela aba. `_header.html` resolve isso com um polling
simples: quando `data-cadastro-desatualizado="true"` esta presente no
`<body>` (atributo setado pelo Jinja a partir de `info_cadastro.desatualizado`),
um `setInterval` de 10 segundos consulta `GET /api/cadastro-status`
(`web_app.py::cadastro_status`, so devolve `{"desatualizado": bool}` a
partir de `produtos_db.info_cadastro_produtos()`) e recarrega a pagina
sozinha (`window.location.reload()`) assim que a resposta vier
`desatualizado: false`. Independente do botao flutuante "Atualizar tudo"
(que so sabe rastrear o proprio fluxo que ele iniciou) — funciona pra
qualquer forma de atualizar o cadastro (FAB, botao individual em
`/atualizacoes`, upload manual de planilha), e so roda nas paginas onde
esse aviso realmente esta presente.

## 5. Regra de negocio: processo de falta

A regra de falta e aplicada somente quando o produto foi encontrado no cadastro. A funcao `avaliar_falta` (`pedido_parser.py`) e a fonte unica dessa decisao — usada tanto para filtrar a planilha principal quanto para montar a planilha de faltas, para as duas nunca ficarem inconsistentes entre si.

Um item e considerado falta quando pelo menos uma das condicoes abaixo e verdadeira:

- `Ativo` do produto e falso; ou
- `Qtd. em Estoque` e igual a zero; ou
- a quantidade pedida e maior que o `Qtd. em Estoque` disponivel, com estoque maior que zero (estoque parcial); ou
- o `Preco Un.` do e-mail e menor que o `Preco Unitario` do cadastro (ver 5.5); ou
- o produto nao vende em `UN` e a quantidade pedida e menor que a menor embalagem cadastrada, nao dando pra fechar nem uma unidade dela (ver 5.8); ou
- a quantidade pedida e zero ou negativa (`Quantidade invalida (N)`) — nenhuma etapa do parsing valida isso antes de `avaliar_falta`, entao uma celula malformada (ex.: "0,00", ou um sinal de menos vindo de digitacao/OCR) e pega aqui em vez de seguir intacta pra planilha final. Mesmo tratamento das demais criticas de estoque/status: bloqueia "manter por divergencia de preco" (5.6).

Quando mais de uma condicao ocorre ao mesmo tempo, todas as criticas aplicaveis entram na mesma celula, separadas por ` / `. As combinacoes possiveis de inatividade/estoque continuam com o texto de sempre:

- `Item inativo e sem estoque` (as duas juntas, quando o estoque e zero);
- `Item inativo`;
- `Sem estoque` (estoque igual a zero);
- `Estoque insuficiente` (estoque maior que zero, mas menor que a quantidade pedida).

`Sem estoque` e `Estoque insuficiente` nunca ocorrem juntas no mesmo item: a primeira cobre estoque zero, a segunda cobre estoque parcial (maior que zero). Quando o item tambem esta inativo, `Item inativo` e `Estoque insuficiente` aparecem como duas criticas separadas, por exemplo: `Item inativo / Estoque insuficiente`.

A critica de divergencia de preco (5.5) e sempre um item adicional na lista, por exemplo: `Item inativo / Divergencia de preco - Preco de tabela, maior que o preco do cliente`.

### 5.1 Itens retirados da planilha principal

Itens encontrados como inativos, com estoque zero ou com estoque insuficiente para a quantidade pedida nao sao incluidos na planilha principal `Pedido_NUMERO_CNPJ.xlsx`.

Eles sao incluidos exclusivamente na planilha de faltas. Isso evita que um item sem disponibilidade seja enviado junto com os itens aptos para exportacao.

Quando TODOS os itens de um pedido caem em falta (nenhum sobra pra planilha principal), o `Pedido_NUMERO_CNPJ.xlsx` daquele pedido simplesmente nao e gerado — so a Falta. Um Pedido com cabecalho e zero linhas nao tem utilidade e podia ser confundido com um pedido processado com sucesso. Isso fica rastreavel:

- um `logger.warning` e emitido (nos dois fluxos, web e lote) citando pedido, CNPJ e arquivo;
- no fluxo web, quando o lote gera mais de uma saida (zip), um `avisos.txt` e incluido junto com o zip listando cada pedido nessa situacao e o nome do `Critica_...xlsx` correspondente — mesmo padrao do `erros.txt` ja existente para arquivos que falharam ao processar;
- quando o lote inteiro e um unico pedido nessa situacao, a resposta ja baixa o `.xlsx` de Critica diretamente (sem zip, como qualquer resultado de arquivo unico) — o proprio nome do arquivo (`Critica_...`, sem nenhum `Pedido_...` em lugar nenhum) e o sinal, sem necessidade de `avisos.txt`.

Nota de nomenclatura: o arquivo exportado e a aba da planilha se chamam "Critica"/"Críticas" (visivel ao usuario) — o nome interno no codigo (`criar_planilha_faltas`, `avaliar_falta`, `CABECALHO_FALTAS` etc.) continua usando "falta", sem mudanca; é so o nome exibido/exportado que mudou.

### 5.2 Itens com estoque parcial

Um produto ativo com estoque maior que zero, mas menor que a quantidade solicitada, tem a critica `Estoque insuficiente` (`avaliar_falta`, `pedido_parser.py`).

Decisao de negocio: em vez de cortar o item inteiro, o sistema exporta **100% do estoque disponivel, arredondado pra baixo** (`math.floor` — so importa pra estoque fracionario) no Pedido principal — e ainda assim gera um registro na planilha de Critica, com a quantidade ORIGINAL solicitada, pra manter rastreabilidade do ajuste. A linha de Pedido ajustada e pintada de **azul claro** (`PREENCHIMENTO_AJUSTE_ESTOQUE`, `#92CDDC`) — cor diferente do amarelo usado pra divergencia de preco mantida (5.6), pra nao confundir os dois tipos de ajuste.

Exemplo:

- quantidade pedida: 12;
- estoque disponivel: 10;
- quantidade exportada no Pedido: `floor(10 * 1.0)` = 10;
- critica gravada: `Estoque insuficiente - exportado 10 de 12 solicitado(s) (100% do estoque disponível)`.

Esse ajuste so vale quando "Estoque insuficiente" e a UNICA critica de estoque/validade/embalagem aplicavel ao item — mesmo criterio de exclusividade usado por `manter_divergencia_preco` (5.6): se o item tambem estiver inativo, com quantidade invalida, ou sem fechar a embalagem minima (5.8), continua sendo cortado 100% como antes, sem ajuste de quantidade. Tambem nao se aplica quando o resultado arredondaria pra zero (so acontece com estoque fracionario menor que 1 unidade, ja que qualquer estoque inteiro >= 1 sempre tem algo pra exportar em 100%) — nesse caso cai no corte total de sempre. Pode coexistir com divergencia de preco (sao independentes): o item e ajustado E a Critica registra os dois motivos juntos, separados por " / ".

A constante que controla essa proporcao (`PROPORCAO_EXPORTACAO_ESTOQUE_PARCIAL`, `pedido_parser.py`) ja foi 0.98 (98%) ate uma decisao de negocio posterior mudar pra 1.0 (100%) — o texto da critica usa essa constante dinamicamente (`int(PROPORCAO_EXPORTACAO_ESTOQUE_PARCIAL * 100)`), entao mudar o valor da constante basta pra mudar tambem o percentual mostrado na planilha, sem precisar editar nenhum texto fixo.

**Fora do escopo desta regra**: estoque ZERADO continua caindo em "Sem estoque", cortado 100%, sem nenhuma mudanca — essa regra so vale quando ha estoque parcial (> 0).

#### Saldo de estoque compartilhado entre pedidos do mesmo lote

Quando um lote (um envio pelo navegador, ou uma rodada de `app.py` processando a pasta `Pedido/`) tem MAIS DE UM pedido pedindo o mesmo produto, cada pedido NAO e mais avaliado contra o estoque "cheio" do cadastro — o estoque e descontado conforme cada pedido anterior do mesmo lote consome, na ordem em que os pedidos sao processados (ordem de upload/dos arquivos na pasta, nao a ordem de conclusao da extracao em paralelo). Sem isso, dois pedidos pedindo o mesmo produto prometeriam a mesma unidade de estoque duas vezes.

Mecanismo (`web_app.py::_executar_processamento_pedidos` e `app.py::processar_arquivo`): um dicionario `estoque_remanescente_lote` (chave: `id_externo` do produto), vivo só durante aquele processamento — nunca persiste entre lotes, nem e gravado em disco. Na primeira vez que um produto aparece no lote, o saldo comeca igual ao estoque do cadastro; a cada item decidido (exportado por completo, ajustado pela regra de estoque parcial, ou cortado — zero), o saldo e descontado por essa quantidade. O dict de validacao do item (`validacao["estoque"]`) e sobrescrito NO LUGAR com o saldo atual antes de `avaliar_falta` rodar — e por ser o mesmo objeto reaproveitado por `calcular_linhas_critica`/`criar_planilha_faltas` mais adiante, a planilha de Critica e o historico de `/relatorios` sempre concordam com o que foi de fato exportado no Pedido.

Exemplo: estoque cadastrado = 10, dois pedidos do mesmo lote pedem 8 cada. O 1º cabe inteiro (8 <= 10, sem critica nenhuma) e consome 8, sobrando 2. O 2º ve o saldo de 2 (nao mais 10) — aí SIM vira "Estoque insuficiente", e exporta `floor(2 * 1.0)` = 2, nao `floor(10 * 1.0)` = 10 (o que aconteceria se o 2º pedido ainda visse o estoque cheio).

Esse saldo compartilhado vale pra QUALQUER consumo de estoque (nao só o ajuste de estoque parcial) — inclusive export completo sem nenhuma critica: dois pedidos de 6 unidades cada, com estoque de 10, sem o saldo compartilhado nenhum dos dois geraria critica (6 <= 10 isoladamente); com o saldo, o 2º ve apenas 4 restantes e a critica de "Estoque insuficiente"/ajuste de estoque parcial passa a se aplicar normalmente.

**Suposicao assumida**: o saldo e por `id_externo` (produto), nao por `(id_externo, tabela_preco)` — baseado em observacao real de que `qtd_estoque` e `local_deposito` costumam vir identicos entre as varias linhas de tabela_preco do mesmo produto (mesmo deposito fisico sincronizado uma vez por tabela de preco). Se um produto genuinamente tiver estoques diferentes por deposito/tabela de preco, essa suposicao precisaria ser revista.

### 5.3 Produto nao encontrado

Quando o produto nao e encontrado no cadastro, ele permanece na planilha principal para nao eliminar um item cuja validacao nao foi possivel — mas a linha e pintada com fonte vermelha (`criar_planilha_pedido`), para o problema nao passar desapercebido. Antes, essa pintura nao era de fato aplicada no fluxo web (`validacoes` nao chegava a ser passado para `criar_planilha_pedido`); isso foi corrigido junto da normalizacao de referencia (secao 3), pela mesma razao: um erro de digitacao na Ref que a normalizacao nao corrigiu precisa ficar visivel, nao sair silenciosamente com o texto bruto do e-mail.

Esse comportamento preserva o pedido original. O item nao gera registro na planilha de faltas, pois nao existem descricao e preco confiaveis no cadastro para preencher os campos exigidos.

### 5.4 Estoque desconhecido

Quando o produto foi encontrado, mas o estoque esta sem valor (`NULL`), o item nao e classificado automaticamente como estoque zero. Ele permanece na planilha principal, pois a ausencia de informacao nao equivale a estoque comprovadamente zerado.

### 5.5 Divergencia de preco

Quando o produto e encontrado no cadastro, o `Preco Un.` extraido da tabela de itens do e-mail (ver secao 3) e comparado com o `Preco Unitario` do cadastro, NORMALIZADO por unidade (ver abaixo). Se o preco do e-mail for **menor** que o preco de tabela normalizado, o item e considerado falta, com a critica:

```text
Divergencia de preco - Preco de tabela, maior que o preco do cliente
```

Regras da comparacao:

- so e avaliada quando o produto foi encontrado no cadastro (produto nao encontrado nao tem preco de tabela para comparar — ver 5.3);
- so e avaliada quando o `Preco Un.` foi extraido com sucesso do e-mail (sempre deveria estar presente; se a extracao falhar, o processamento do arquivo inteiro ja para com erro antes de chegar aqui);
- preco igual ou maior que o de tabela **nao** e divergencia — so dispara quando o preco do pedido e estritamente menor;
- a comparacao e feita em CENTAVOS (os dois valores arredondados pra 2 casas antes do `<`), nao no valor cru de ponto flutuante — `preco_pedido` quase sempre vem de uma divisao (`Valor Unitario / Emb`, ver 3.1) e `preco_tabela` tambem pode vir de uma (`preco_unitario_normalizado`, 5.5), e ponto flutuante nao representa exatamente a maioria dos decimais (ex.: `49.80/12` vira `4.1499999999999995` em Python, nao `4.15`). Sem o arredondamento, dois precos IGUAIS em reais (R$ 4,15 contra R$ 4,15) comparados no valor cru geravam uma divergencia falsa so pelo ruido da representacao binaria — bug real encontrado no produto `0502-ME0001751` (`49,80 / 12` = `4,15`, igual ao cadastro, mas criticado como "preco de tabela maior");
- e independente das condicoes de inativo/sem estoque (5): um item pode ser falta so por divergencia de preco, mesmo ativo e com estoque de sobra.

Itens com divergencia de preco tambem sao retirados da planilha principal (mesmo comportamento de 5.1), **a menos que** o usuario opte por mante-los (ver 5.6).

**Normalizacao do preco de tabela por unidade** (`pedido_parser.preco_unitario_normalizado`) — bug real de producao corrigido apos um teste do usuario: `produtos.preco_unitario` (sincronizado do `UnitPrice` do Salesforce) so e garantidamente "por unidade individual" quando o produto tem `UN` cadastrada entre as embalagens (secao 4.1). Quando NAO tem (so vende empacotado), o `UnitPrice` do Salesforce se refere ao preco da EMBALAGEM de referencia — a MESMA que `escolher_embalagem_exportacao` prefere na hierarquia por tipo (5.8: `CX` sempre por ultimo), nao a um valor ja por unidade. Caso real que revelou isso: produto `0502-ME0768826`, sem `UN`, com `DZ`=12 e `CX`=6 — `UnitPrice`=65,40 e o preco da `DZ` (duzia) inteira, nao da unidade; dividido por 12 da o preco por unidade (5,45), que e o valor realmente comparavel com `item["preco_pedido"]` (sempre por unidade). Sem essa normalizacao, esse item era marcado (errado) como divergencia de preco, porque 65,40 brutos sao muito maiores que o preco por unidade do pedido. A normalizacao e aplicada tanto na decisao de falta (`avaliar_falta`) quanto nas colunas "Preco de Tabela"/"Valor Total de Tabela" exibidas na planilha de faltas (`criar_planilha_faltas`) — as duas usam sempre o mesmo valor normalizado, nunca o bruto do cadastro, pra decisao e exibicao nunca ficarem inconsistentes entre si. Produto sem NENHUMA embalagem cadastrada mantem o preco sem alteracao (mesma rede de seguranca de 5.8).

### 5.6 Manter itens com divergencia de preco (opcional, por lote)

No modal de geracao de arquivos (`/`), um checkbox ("Manter no pedido os itens com divergencia de preco?") decide, para o lote inteiro, se itens cuja unica critica e divergencia de preco devem continuar na planilha principal em vez de serem cortados. Desmarcado por padrao (comportamento de 5.5, sem mudanca).

Regras:

- so se aplica quando divergencia de preco e a UNICA critica do item — se o item tambem estiver inativo, sem estoque ou com estoque insuficiente, ele e cortado normalmente, independente dessa escolha;
- quando se aplica, o item permanece na planilha principal (`avaliar_falta` retorna `mantido_por_divergencia=True`) e a linha correspondente e pintada de amarelo (preenchimento de celula, nao a fonte) em ambas as planilhas: a que ele permanece (Pedido) e a planilha de Faltas (onde ele continua aparecendo como registro, nao como corte).
- a escolha e enviada em `/processar` como o campo de formulario `manter_divergencia_preco` (`"true"`/`"false"`), lido uma vez por requisicao e aplicado a todos os arquivos do lote.
- o processamento em lote offline (`app.py`, sem UI) nao tem como perguntar isso ao usuario — usa sempre o padrao (`False`, corta como antes).

### 5.7 Juntar todos os pedidos num unico arquivo de Pedido (opcional, por lote)

No mesmo modal, um segundo checkbox ("Juntar todos os pedidos em um unico arquivo de Pedido?") decide se cada pedido do lote vira seu proprio `Pedido_NUMERO_CNPJ.xlsx` (padrao, comportamento de sempre) ou se todos os pedidos sao escritos numa unica planilha. Especialmente util com `.pdf` (secao 3.1), onde um unico arquivo ja pode trazer varios pedidos — sem essa opcao, viram varios `Pedido_...xlsx` no zip; com ela, viram um so.

Regras:

- a Falta **nao muda** — continua sendo gerada uma por pedido, independente dessa escolha; so o Pedido principal e afetado;
- cada item grava o proprio `numero_pedido` (`item["numero_pedido"]`) antes de entrar na planilha combinada — e o que permite que a coluna "Mensagem Nota Fiscal" (`linha_da_planilha`) mostre o numero correto de cada linha mesmo com itens de pedidos diferentes misturados na mesma aba; `criar_planilha_pedido`/`linha_da_planilha` preferem esse valor por item e so caem pro parametro `numero_pedido` da funcao (unico, para toda a planilha) quando o item nao tem o proprio — e assim que o caminho de 1-pedido-por-arquivo de sempre continua funcionando sem mudanca nenhuma;
- o nome do arquivo combinado e `Pedido_{raiz_do_cnpj}_combinado.xlsx` — a raiz (8 primeiros digitos) e usada porque todos os pedidos de um mesmo lote ja sao garantidamente da mesma empresa (ver `/identificar-pedidos`), mas podem ser de filiais (CNPJs completos) diferentes;
- se, depois do corte de faltas, nenhum item sobrar de NENHUM pedido, o arquivo combinado simplesmente nao e gerado (mesma logica de 5.1 aplicada ao conjunto inteiro);
- a escolha e enviada em `/processar` como o campo de formulario `juntar_pedidos_em_um_arquivo` (`"true"`/`"false"`); o processamento em lote offline (`app.py`) nao tem essa opcao — sempre gera um arquivo por pedido.

### 5.8 Conversao de Emb/Quantidade para produtos que nao vendem em UN

O pedido do cliente e sempre recebido em unidade (`UN`) — e o que `item["quantidade"]` guarda desde a extracao do e-mail/PDF. Mas nem todo produto vende em `UN`: alguns so vendem empacotados (`CX`, `CT`, `DZ`...), e a planilha de Pedido precisa gravar a `Emb`/`Quantidade` nesse formato de empacotamento, nao em unidades. `pedido_parser.escolher_embalagem_exportacao(quantidade_un, estoque, embalagens)` decide isso a partir das embalagens cadastradas pro produto (secao 4.1):

1. produto tem `UN` cadastrada, ou nao tem NENHUMA embalagem cadastrada (sincronizacao nunca trouxe, ou cadastro manual sem esse dado) -> exporta em `UN`, quantidade original, sem conversao nenhuma — e a rede de seguranca que preserva o comportamento de sempre;
2. produto nao tem `UN`, mas tem outras embalagens: entre as que dividem a quantidade pedida exato, usa a de MAIOR prioridade numa hierarquia por TIPO de embalagem (`pedido_parser._nivel_prioridade_embalagem`) — nao pelo valor numerico do fator de conversao. A hierarquia (decisao de negocio, revista apos um caso real de producao) e: `CX` e sempre a ULTIMA opcao entre as nao-`UN`; qualquer outro tipo (`DZ`, `CT`, `FD`, ou um tipo nao previsto que venha a aparecer) fica num nivel preferido sobre `CX`. Entre duas do MESMO nivel que dividam exato, desempata pelo MENOR fator de conversao. Exemplo real: produto `0502-ME0766895` tem `CX`=6 e `DZ`=12 — as duas dividem 72 exato, mas o correto e `Emb=DZ, Quantidade=6`, NAO `Emb=CX, Quantidade=1` só porque `CX` tem o fator menor (`CX` so seria escolhida se fosse a UNICA que fechasse exato — ver exemplo do item 4 abaixo com `CT`=6/`CX`=72, onde so ha uma opcao nao-`CX`);
3. nenhuma embalagem divide a quantidade exato: so pode ser usada pra arredondar uma embalagem que caiba pelo menos um pacote dela (fator de conversao <= quantidade pedida); entre as que cabem, a mesma hierarquia (tipo, depois menor fator) decide qual usar — uma embalagem do nivel preferido que nao cabe nem um pacote cede lugar pra uma de nivel inferior que caiba. Se NENHUMA embalagem couber nem um pacote (quantidade pedida menor que a menor delas, entre TODAS, independente do nivel) -> vira uma critica de falta em vez de `(Emb, Quantidade)` — ver 5 (quinta condicao) e 5.1: o item e cortado da planilha principal, nao exportado com uma quantidade zerada ou sem sentido;
4. escolhida a embalagem do passo 3, arredonda a quantidade de embalagens pra CIMA se o estoque (em `UN`) cobrir esse arredondamento (nunca manda menos que o cliente pediu), senao arredonda pra BAIXO (nunca promete estoque que nao existe). Estoque desconhecido (`NULL`) e tratado como "nao cobre" — arredonda pra baixo. Exemplo (sem embalagem dividindo exato): produto com `CT`=6 e `CX`=72 — se nenhuma fechar a conta, `CT` (nivel preferido) e usada pra arredondar, nao `CX`.

O preco (`Preco Unitario` do cadastro) NAO precisa de conversao nessa regra: o campo `UnitPrice` do Salesforce ja vem por unidade (`UN`), confirmado com um produto real do cadastro (`0502-ME0761214`, `UnitPrice=7,35` em todas as tabelas de preco) — multiplicar pelo fator de conversao daria o preco por embalagem, mas a planilha de Pedido sempre grava preco por `UN`/quantidade em `UN` nas demais contas (5.5, 7), so a `Emb`/`Quantidade` exportadas mudam de unidade.

Pontos de implementacao importantes:

- a conversao e aplicada como parte de `avaliar_falta` (nao uma funcao separada chamada antes/depois) — e a mesma fonte unica de decisao da secao 5, preservando a garantia de que Pedido e Falta nunca ficam inconsistentes entre si quanto a quais itens sao falta;
- a critica de embalagem minima nao fechada entra na mesma lista interna que "Item inativo"/"Sem estoque"/"Estoque insuficiente" — bloqueia a opcao de "manter por divergencia de preco" (5.6) igual essas criticas ja bloqueavam: nao fazer sentido "manter" um item que nao fecha a embalagem minima so porque o usuario pediu pra manter divergencias de preco;
- `web_app.py` (job assincrono) e `app.py` (lote offline) aplicam a conversao do mesmo jeito, numa CÓPIA do item (`dict(item)`), nunca no item original — o item original e compartilhado com a planilha de Faltas (gerada a partir da lista `itens` completa, nao da lista ja filtrada/convertida `itens_exportados`), que precisa continuar mostrando a quantidade pedida em `UN` pra "Quantidade do Pedido"/"Valor Total Pedido"/"Valor Total de Tabela" baterem. Mutar o item original corromperia esses calculos quando o mesmo item aparece nas duas planilhas (ex.: mantido por divergencia de preco, 5.6);
- `pedido_parser._embalagens_validas` filtra embalagens com fator de conversao utilizavel (`is not None` e `> 0`) — de propósito, nao um teste de verdade simples (`if fator_conversao:`), que trataria um fator gravado como `0` (dado ruim de sincronizacao/correcao manual) como "ausente" so por ser falsy em Python. Mais importante: a checagem "produto tem UN?" (`tem_un`, nos itens 1 e no preco normalizado acima) e feita na lista BRUTA de embalagens, ANTES desse filtro — uma linha `UN` com fator corrompido (`0`) ainda conta como "produto vende em UN" (esse ramo nem usa o fator pra nada), evitando que um dado ruim faca o pedido ser convertido pra uma embalagem empacotada por engano.

## 6. Planilha principal

A planilha principal usa a aba `Pedidos` e as colunas (ambas as planilhas — Pedido e Critica — tem a largura de cada coluna ajustada pro tamanho do texto do cabecalho, via `pedido_parser._ajustar_largura_colunas_pelo_cabecalho`, pra nao abrir no Excel com o proprio titulo da coluna cortado):

1. `CNPJ`;
2. `Vendedor`;
3. `Filial`;
4. `Tipo`;
5. `Condicao de Pagamento`;
6. `Produto`;
7. `Emb`;
8. `Quantidade`;
9. `Mensagem Nota Fiscal`.

Nome do arquivo (`pedido_parser.gerar_nome_arquivo_pedido`):

```text
Pedido_(numero_do_pedido)_(cnpj_do_cliente)_(razao_social).xlsx
```

A razao social e sanitizada antes de entrar no nome do arquivo (caracteres invalidos em nome de arquivo do Windows — `\ / : * ? " < > |` — viram espaco), mesma regra de `gerar_nome_arquivo_critica` (secao 7); quando a razao social nao foi extraida do pedido (vazia), o nome do arquivo fica so `Pedido_(numero_do_pedido)_(cnpj_do_cliente).xlsx`, sem deixar um "_" sobrando no final.

Um item mantido no pedido por decisao do usuario apesar da divergencia de preco (ver 5.6) tem a linha pintada de amarelo (preenchimento de celula).

### 6.1 Vendedor e Condicao de Pagamento (selecao do usuario)

No processamento web, as colunas `Vendedor` (2) e `Condicao de Pagamento` (5) nao sao mais fixas — sao escolhidas pelo usuario no modal exibido ao clicar em "Gerar arquivos" em `/`, e sobrescritas em cada `item` logo apos o parse do e-mail (ver `web_app.py::processar`). `pedido_parser.py` continua com os valores fixos como default (`"8888"` / `"RPPI - 55 DIAS"`), usados apenas pelo processamento em lote offline (`app.py`), que nao tem UI.

Fluxo:

1. Ao selecionar os arquivos e clicar em "Gerar arquivos", o front-end chama `POST /identificar-pedidos`, que extrai numero do pedido e CNPJ de cada arquivo (reaproveitando `extrair_itens_do_email`, sem gerar planilha). A requisicao e recusada (HTTP 409) apenas se os arquivos selecionados pertencerem a **empresas diferentes** — comparando a raiz do CNPJ (os 8 primeiros digitos, que identificam a empresa independente da filial). Arquivos de filiais diferentes da mesma empresa (mesma raiz, CNPJ completo diferente) sao aceitos no mesmo lote, porque vendedor/condicao sao escolhidos por empresa, nao por CNPJ completo nem por pedido individual. A resposta traz `cnpjs`: a lista de todos os CNPJs completos (filiais) encontrados no lote.

   Esse bloqueio pode ser desligado em `/config` (checkbox "Permitir misturar empresas diferentes no mesmo lote", card "Configuracoes gerais") — persistido em `app_config.py`/`config_permitir_multiplas_empresas.txt` (mesmo padrao de arquivo de `salesforce/config.py`), lido por `GET /api/configuracoes` e alterado por `POST /api/configuracoes/permitir-multiplas-empresas`. O bloqueio fica ATIVO por padrao (arquivo ausente, ou qualquer coisa diferente de `"true"`) — so para de valer quando o usuario liga essa opcao explicitamente; e uma valvula de escape pra quem sabe o que esta fazendo, nao uma mudanca no comportamento padrao. Com a opcao ligada, `/api/vendedores`/`/api/condicoes-pagamento` (passo 2 abaixo) continuam combinando as opcoes de TODAS as filiais do lote — agora de empresas diferentes tambem —, e o nome do arquivo combinado (5.7) usa a raiz de CNPJ de um dos pedidos do lote (nao necessariamente representativa de todas as empresas misturadas, quando a opcao esta ligada).
2. Com a lista de CNPJs do lote, o front-end busca `GET /api/vendedores?cnpjs=cnpj1,cnpj2,...` e `GET /api/condicoes-pagamento?cnpjs=cnpj1,cnpj2,...` (aceitam tambem `cnpj` no singular, para compatibilidade), que combinam as opcoes de `vendedores_cliente` e `condicoes_pagamento_cliente` (`produtos_db.py`) de todas as filiais do lote — um codigo de vendedor ou uma condicao cadastrados em mais de uma filial aparece uma unica vez na lista. Se a lista de condicoes de pagamento vier vazia, a geracao e bloqueada com uma mensagem clara — nao abre o modal. A lista de vendedores vazia **nao** bloqueia mais (ver 6.1.1) — o modal abre do mesmo jeito.
3. O modal pede um vendedor (select `<codigo> - <nome>`, grava so o codigo) e uma condicao de pagamento — validos para todas as filiais do lote. Um checkbox ("Aplicar a condicao de pagamento para todos os pedidos?"), marcado por padrao, decide se a mesma condicao vale para todo o lote ou se cada pedido do lote tem seu proprio seletor independente. Outro checkbox ("Manter no pedido os itens com divergencia de preco?"), desmarcado por padrao, decide o comportamento descrito em 5.6.

#### 6.1.1 Cadastro manual de vendedor (sem depender do Salesforce)

Abaixo do seletor de vendedor, um link "+ Cadastrar vendedor manualmente" abre um miniformulario (codigo + nome, nome opcional) — pensado para quando a sincronizacao com o Salesforce nunca rodou, ou nao tem o vendedor certo pra aquele cliente. Ao salvar:

- o front-end chama `POST /api/vendedores` com `{cnpjs, codigo_vendedor, nome_vendedor}` — `cnpjs` e a mesma lista de filiais do lote atual (passo 1 acima), entao o vendedor cadastrado fica valido pra todas elas, nao so pra uma;
- o backend grava em `vendedores_cliente` pelo mesmo caminho que a sincronizacao do Salesforce usa (`produtos_db.importar_vendedores_normalizados`) — **nao e um valor avulso so pra essa geracao**: fica salvo e disponivel nas proximas vezes tambem, igual um vendedor vindo do Salesforce. Gravado com `origem="manual"` (ver 6.3) — nunca e apagado por uma sincronizacao futura, mesmo que nao venha nela;
- a resposta ja devolve a lista de vendedores atualizada; o front-end repopula o select, seleciona o vendedor recem-cadastrado e fecha o miniformulario — sem precisar recarregar a pagina nem reabrir o modal;
- quando a lista de vendedores do lote vem vazia, o miniformulario ja abre expandido automaticamente (em vez do bloqueio que existia antes).
4. Ao confirmar, o front-end envia a mesma requisicao de sempre para `POST /processar`, com campos extras: `vendedor`, `aplicar_condicao_para_todos` (`"true"`/`"false"`), `manter_divergencia_preco` (`"true"`/`"false"`), e ou `condicao_pagamento` (modo unico) ou `condicoes_por_pedido` (JSON `{numero_pedido: plpag}`, modo individual). `/processar` valida a presenca desses campos (e, no modo individual, que todo pedido do lote tenha uma condicao) antes de gerar qualquer arquivo. `/processar` nao tem (nem precisa ter) a restricao de raiz de CNPJ de `/identificar-pedidos`: cada arquivo e resolvido pelo seu proprio CNPJ completo (`produtos_db.resolver_itens_com_detalhes`), so o vendedor/condicao escolhidos e que sao os mesmos para todos os arquivos do lote.

### 6.2 Vendedores e condicoes de pagamento por cliente (sincronizacao Salesforce)

Duas tabelas novas em `produtos.db`, no mesmo padrao de `clientes_tabela_preco`:

- `vendedores_cliente (cnpj, codigo_vendedor, nome_vendedor, atualizado_em, origem)` — chave primaria `(cnpj, codigo_vendedor)`, um cliente pode ter varios vendedores. `origem` ('salesforce' ou 'manual') distingue de onde veio a ultima escrita — ver 6.3.
- `condicoes_pagamento_cliente (cnpj, plpag, atualizado_em)` — chave primaria `(cnpj, plpag)`, um cliente pode ter varias condicoes. `plpag` e gravado exatamente como o campo `Name` retornado pelo Salesforce, sem nenhum parsing — e o mesmo valor exibido no seletor do modal e gravado na coluna `Condicao de Pagamento`.

Alimentadas pelos botoes "Atualizar Vendedores" e "Atualizar Condicoes de Pagamento" em `/atualizacoes`, mesmo mecanismo dos botoes existentes ("Atualizar Produtos", "Atualizar Tabela do Cliente"): a extensao do navegador executa a SOQL (generica, via `SF_QUERY` — nenhuma mudanca na extensao foi necessaria) e o resultado e enviado para `POST /api/salesforce/sync-sellers` / `POST /api/salesforce/sync-payment-terms`, que fazem upsert nas tabelas acima. As SOQLs de fabrica ficam em `salesforce/queries.py` (`QUERY_VENDEDORES_SINCRONIZACAO`, `QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO`) e podem ser customizadas via `/config` (mesmo padrao de `obter_/salvar_/restaurar_query_*` das demais).

### 6.3 Reconciliacao: removendo o que sumiu da sincronizacao

Ate pouco tempo atras, `importar_produtos_normalizados`/`importar_clientes_normalizados`/`importar_vendedores_normalizados`/`importar_condicoes_pagamento_normalizadas` (`produtos_db.py`) so faziam upsert — um produto desativado no Salesforce, ou uma conta que perdeu o catalogo de precos associado, ficava **para sempre** no `produtos.db` local, sem nenhum aviso. Risco real: um pedido podia validar contra uma tabela de preco ja invalida no Salesforce, silenciosamente.

Como cada sincronizacao via extensao ja traz o estado completo e atual daquela entidade (as consultas de fabrica em `salesforce/queries.py` nao sao incrementais — cobrem todo o universo do filtro de organizacao/CNPJ configurado), a correcao foi: o que nao veio nesta chamada nao existe mais e deve ser removido, nao so ignorado.

- As quatro funcoes passaram a aceitar `reconciliar: bool = False` (`keyword-only`). Quando `True`, ao final do upsert do lote elas chamam `_reconciliar_por_chave` (cria uma tabela temporaria com as chaves do lote atual e faz `DELETE ... WHERE NOT EXISTS` — evita o limite de parametros do SQLite que um `NOT IN (...)` gigante teria com milhares de produtos) e devolvem `(total_gravado, total_removido)` em vez de so `int`.
- **So os endpoints de sincronizacao completa** (`/api/salesforce/sync-products`, `/sync-clients`, `/sync-sellers`, `/sync-payment-terms`) passam `reconciliar=True`. A rota de cadastro manual de vendedor (`POST /api/vendedores`, secao 6.1.1) chama a mesma `importar_vendedores_normalizados` com um lote PARCIAL (so o vendedor novo) — por isso o padrao e `False`: reconciliar ali apagaria todos os outros vendedores dos CNPJs envolvidos. `importar_produtos`/`importar_clientes` (upload de planilha `.xlsx`) tambem nunca reconciliam — o problema e especifico da sincronizacao Salesforce (consulta ao vivo), nao do upload manual.
- **Guard-rail de seguranca**: se a reconciliacao removeria mais de 50% dos registros existentes (so quando ja havia pelo menos 5), a sincronizacao inteira e abortada — `ValueError`, `conn.rollback()` explicito antes de levantar, nada e commitado. Protege contra uma consulta SOQL customizada (editavel em `/config`) acidentalmente mais estreita que o universo real, que senao apagaria a maior parte do cadastro de uma vez so. O erro chega ao front-end como HTTP 409 (`code: RECONCILIACAO_ABORTADA`) e aparece na mensagem de erro normal da tela de Atualizacoes.
- **Forcar mesmo assim**: quando a consulta estreita e deliberada (nao um erro de configuracao), o usuario pode confirmar a remocao apesar do aviso. As 4 funcoes `importar_*_normalizados` aceitam `forcar: bool = False` (pula `_aplicar_guarda_reconciliacao` inteira quando `True`), os 4 endpoints de sincronizacao leem `forcar` do corpo da requisicao, e `templates/atualizacoes.html` mostra um modal de confirmacao com a mensagem exata do erro (`RECONCILIACAO_ABORTADA`) e reenvia a mesma chamada com `forcar: true` quando o usuario confirma — sem precisar editar codigo manualmente a cada vez que isso acontece.
- Quando ha remocao, o front-end (`templates/atualizacoes.html`) mostra o total na propria mensagem de sucesso (ex.: "9668 linha(s) gravada(s), 3 removida(s).") — a visibilidade de que algo foi removido e intencional, nao silenciosa.

#### `vendedores_cliente` nunca reconcilia cadastro manual

`vendedores_cliente` e a UNICA das 4 tabelas reconciliadas que tambem recebe escrita de uma fonte diferente da sincronizacao: o cadastro manual de vendedor (secao 6.1.1, `POST /api/vendedores`). Sem distincao de origem, uma sincronizacao "completa" removeria um vendedor cadastrado a mao so porque ele nao veio naquele lote — bug real detectado em producao (a mensagem de erro "removeria X de Y" incluia vendedores manuais que nunca deveriam estar sujeitos a reconciliacao nenhuma).

Correcao: coluna `origem TEXT NOT NULL DEFAULT 'manual'` em `vendedores_cliente` (migracao preguicosa pra bancos existentes — linhas antigas, de origem desconhecida, ganham `'manual'` por seguranca, protegendo-as em vez de arrisca-las numa reconciliacao futura). `importar_vendedores_normalizados` ganhou o parametro `origem: str = "manual"`: a sincronizacao Salesforce (`/api/salesforce/sync-sellers`) sempre passa `origem="salesforce"` explicitamente; o cadastro manual usa o default sem precisar passar nada. O UPSERT (`_SQL_UPSERT_VENDEDOR`) sempre grava a origem da escrita mais recente (mesma logica de "ultima escrita vale" ja usada pra `nome_vendedor`/`atualizado_em`) — entao um vendedor manual que depois aparece numa sincronizacao real vira `'salesforce'` naturalmente, e passa a valer a reconciliacao pra ele dali em diante.

`_reconciliar_por_chave` ganhou o parametro opcional `filtro_origem` — quando informado, o `DELETE` so remove linhas cuja coluna `origem` bata com esse valor. So `vendedores_cliente` passa isso (`filtro_origem="salesforce"`); as outras 3 tabelas reconciliadas (`produtos`, `clientes_tabela_preco`, `condicoes_pagamento_cliente`) nao tem coluna `origem` — nunca tiveram esse problema, porque nao tem nenhum caminho de escrita manual avulsa misturado com a sincronizacao.

## 7. Planilha de faltas

A planilha de faltas usa a aba `Críticas` e possui exatamente as seguintes colunas:

1. `CNPJ`: CNPJ do cliente, extraido do e-mail;
2. `Numero do Pedido`: extraido do e-mail;
3. `Cod. Acrus`: codigo numerico do item tal como veio na coluna "Produto" da tabela de itens do e-mail (`codigo_acrus`) — diferente da `Ref` (alfanumerica) usada para montar a coluna `Produto` da planilha principal (ver secao 6);
4. `EAN`: campo `ean` do cadastro de produtos (`produtos.db`), do produto encontrado — nao e o EAN eventualmente lido do e-mail;
5. `Codigo do Produto`: codigo do item no pedido;
6. `Descricao do Produto`: `Nome do Produto` do cadastro;
7. `Quantidade Pedida`: quantidade original extraida do e-mail, sem nenhum ajuste;
8. `Quantidade Atendida`: quanto dessa quantidade foi efetivamente exportado no Pedido principal — `quantidade_ajustada` (ver secao 5.2) quando o item foi ajustado por estoque parcial; a propria `Quantidade Pedida` quando o item foi mantido 100% no Pedido por decisao do usuario (ver 5.6, divergencia de preco); `0` quando o item foi cortado por completo (sem estoque, inativo, embalagem minima nao fechada, quantidade invalida);
9. `Quantidade em Falta`: sempre `Quantidade Pedida` menos `Quantidade Atendida` — ex.: ajustado por estoque parcial (pedida 12, atendida 9, falta 3); mantido por divergencia de preco (pedida 12, atendida 12, **falta 0**, 100% entregue); corte total (pedida 12, atendida 0, falta 12);
10. `Preco do Pedido`: preco unitario do item tal como veio no e-mail do pedido (coluna "Preco Un." da tabela de itens, antes chamada de `Preco Un.` nesta planilha), nao o preco do cadastro;
11. `Valor Total Pedido`: `Quantidade Pedida` multiplicado por `Preco do Pedido` quando o item foi mantido por divergencia de preco (o valor cheio nao soma com `Quantidade em Falta`, que e 0 nesse caso — ver `valor_total_critica_liquida` em `produtos_db.py`, que depende desse valor cheio pra "Valor Bruto"/"Valor Liquido" em `/relatorios` baterem); nos demais casos, `Quantidade em Falta` multiplicado por `Preco do Pedido`. Vazio se os valores envolvidos nao estiverem disponiveis;
12. `Preco de Tabela`: `Preco Unitario` do cadastro (antes chamada de `Valor Unitario`);
13. `Valor Total de Tabela`: mesma regra do item 11, usando `Preco de Tabela` no lugar de `Preco do Pedido`;
14. `Critica`: motivo da falta.

Itens mantidos no pedido principal por decisao do usuario (ver 5.6) continuam aparecendo aqui tambem, como registro — com a linha pintada de amarelo (preenchimento de celula) em vez de sem cor.

Nome do arquivo (`pedido_parser.gerar_nome_arquivo_critica`):

```text
Critica_(numero_do_pedido)_(cnpj_do_cliente)_(razao_social).xlsx
```

A razao social e sanitizada antes de entrar no nome do arquivo (caracteres invalidos em nome de arquivo do Windows — `\ / : * ? " < > |` — viram espaco, ex.: "VANGUARDA S/A" vira "VANGUARDA S A"); quando a razao social nao foi extraida do pedido (vazia), o nome do arquivo fica só `Critica_(numero_do_pedido)_(cnpj_do_cliente).xlsx`, sem deixar um "_" sobrando no final.

A planilha de faltas so e criada quando existir pelo menos um item em falta (ver secao 5).

## 8. Saidas por modo de processamento

### Processamento web

O usuario envia um ou mais e-mails pelo navegador.

- Sem faltas e com apenas um pedido: pode ser baixado diretamente o `.xlsx` principal.
- Com faltas, ou com mais de um arquivo processado: os arquivos sao reunidos em `pedidos_exportados.zip`.
- O ZIP pode conter o pedido principal, a planilha `Critica_...xlsx` e, se necessario, `erros.txt` e `avisos.txt` (ver 5.1 — pedidos onde todos os itens foram para Critica e nenhum Pedido foi gerado).

**`/processar` e assincrono**, para permitir que o navegador mostre o progresso real `processados/total` em lotes grandes (uma barra "perdida" no fim de uma lista enorme de arquivos deixava de ser visivel sem rolar a pagina — ver `index.html`, `.loader-overlay`):

1. `POST /processar` valida vendedor/condicao de pagamento/cadastro atualizado (igual a antes) e, se tudo ok, le todos os arquivos enviados para memoria, cria um job em `web_app._JOBS` (dict em memoria, protegido por `threading.Lock`) e dispara o processamento de fato numa `threading.Thread` separada. Responde de imediato com `{"ok": true, "job_id": ..., "total": N}` (HTTP 202) — os erros de validacao de antes do job (vendedor ausente, cadastro desatualizado etc.) continuam voltando sincronos (400/409), sem job.
2. `GET /processar-status/<job_id>` devolve `{"processados": X, "total": N, "concluido": bool}` — o front-end consulta a cada 500ms e atualiza o texto do loader.
3. Quando `concluido=true`, o front busca `GET /processar-resultado/<job_id>`: devolve o `.xlsx`/`.zip` final (mesmo formato de antes) ou, se o lote falhou (ex.: nenhum arquivo processavel, pedido sem condicao de pagamento individual), o texto de erro com o mesmo status code que `/processar` devolvia de forma sincrona antes dessa mudanca. O job e removido da memoria assim que o resultado e servido (ou quando expira, apos 1h, via `_limpar_jobs_antigos`) — evita acumular `.xlsx`/`.zip` grandes indefinidamente em memoria se a aba for fechada antes do fim.

**`_executar_processamento_pedidos` roda em duas fases** (ver `pedido_parser.parsear_arquivo_pedido`):

1. **Extracao, em paralelo** (`ProcessPoolExecutor`, um pool por job, dimensionado como `min(quantidade_de_arquivos, os.cpu_count())`): cada arquivo e extraido (`extrair_itens_do_email`) num processo separado. Essa e a etapa que concentra quase todo o tempo de um `.msg` real — quando o e-mail nao tem corpo HTML nativo, a biblioteca `extract_msg` precisa de-encapsular o corpo RTF via `RTFDE` (parse gramatical completo, biblioteca `lark`), o que e CPU pura em Python puro, presa ao GIL. Threads nao ajudam nisso (nao ha paralelismo real de CPU entre threads Python); processos sim. Medido com 6 copias de um `.msg` real (28 itens, corpo RTF de 645KB): ~79s processando um por vez (serial) contra ~27s em paralelo nessa maquina (10 nucleos fisicos, arquitetura hibrida P/E-core — o ganho real tende a variar com o hardware). O contador `processados` avanca a cada arquivo que termina essa fase (via `as_completed`), entao e aqui que o usuario ve o progresso andar mais rapido que antes.
2. **Resolucao no cadastro + geracao das planilhas, serial** (como antes da paralelizacao): usa SQLite (`produtos_db`) e `openpyxl` — cada arquivo custa bem menos de 1s aqui, nao compensa a complicacao de paralelizar. So entao o job e marcado `concluido`.

No Windows, o executavel empacotado (PyInstaller) precisa de `multiprocessing.freeze_support()` logo no inicio do bloco `if __name__ == "__main__":` — sem isso, cada processo worker tentaria relançar a aplicacao inteira em vez de só rodar a tarefa recebida. Por isso, durante o processamento de um lote `.msg`, e normal aparecerem temporariamente varios processos do executavel na lista de tarefas (um por worker) — eles terminam e somem sozinhos.

### Processamento em lote

O comando `app.py` le arquivos da pasta `Pedido/`:

- grava a planilha principal em `Excel/`, exceto quando todos os itens foram para Falta (ver 5.1 — nesse caso so a planilha de faltas e gravada, e um aviso fica no log);
- grava a planilha de faltas em `Excel/`, quando aplicavel;
- move o e-mail processado para `Compilado/`.

## 9. Regras de nomes e colisao

No processamento web, nomes de pedidos repetidos recebem sufixo numerico para evitar sobrescrita, por exemplo:

```text
Pedido_100_12345678900000.xlsx
Pedido_100_12345678900000_1.xlsx
```

A regra atual de faltas usa `Critica_NUMERO_CNPJ_RAZAOSOCIAL.xlsx` (ver 7). Para operacoes com varios pedidos de mesmo CNPJ e numero, recomenda-se controlar colisao de nomes antes de gravar os arquivos.

## 10. Pre-condicoes operacionais

Antes de exportar pedidos pelo sistema web:

1. importar o cadastro atualizado de produtos;
2. importar a relacao de clientes e tabelas de preco;
3. confirmar que o cadastro de produtos esta dentro do prazo de validade;
4. enviar os arquivos `.eml` ou `.msg`.

## 11. Relatorios e Dashboard (`/relatorios`)

A cada pedido processado (seja pelo processamento web, seja em lote), `web_app.py::_executar_processamento_pedidos` grava um registro no historico via `produtos_db.registrar_pedido_processado` — numa tentativa isolada em try/except propria, que nunca bloqueia a entrega do Pedido/Critica se a gravacao falhar (so loga um aviso). Duas tabelas:

- `pedidos_historico`: um registro por pedido processado — numero, CNPJ, razao social, vendedor, condicao de pagamento, se gerou Pedido/Critica (ou os dois), valores totais e `processado_em`.
- `itens_historico`: uma linha por item, com `origem` (`'pedido'` ou `'critica'`) — cada linha do Pedido final e cada linha da planilha de Critica (secao 7) viram um registro aqui, com os mesmos campos (codigo Acrus/Ref, EAN, descricao, quantidade, preco/valor do pedido e da tabela, motivo da critica quando aplicavel).

Pra itens de origem `'pedido'`, o `valor_total` gravado usa SEMPRE a quantidade em UN (a mesma usada pra calcular `preco_pedido`, que vem do e-mail/PDF nessa unidade) — nao a quantidade ja convertida pra Emb/Quantidade da planilha de Pedido (ver `escolher_embalagem_exportacao`, secao 6), que pode estar em caixas/duzias. `web_app.py::_executar_processamento_pedidos` calcula esse valor ANTES da conversao de embalagem poder trocar a quantidade do item (lista paralela `valores_totais_exportados`), exatamente pra nao subestimar o valor em ate "fator de conversao" vezes quando o produto nao vende em UN — bug real corrigido nesta versao (um item exportado como "6 CX" tinha valor calculado como 6 x preco por UN, em vez da quantidade real pedida, ex. 72 x preco por UN).

O historico so comeca a existir a partir do momento em que essa gravacao foi introduzida — nao ha importacao retroativa de planilhas `.xlsx` geradas antes disso.

Reprocessar o mesmo pedido (mesmo `numero_pedido` + `cnpj_cliente` — a mesma chave usada em `gerar_nome_arquivo_pedido`/`gerar_nome_arquivo_critica` pra identificar um pedido) **substitui** o registro anterior no historico em vez de duplicar: `registrar_pedido_processado` apaga a linha antiga de `pedidos_historico` (e os `itens_historico` ligados a ela) antes de inserir a nova. Decisao de negocio: evita inflar contagens/valores nos relatorios agregados quando o usuario reprocessa por engano ou so pra corrigir vendedor/condicao de pagamento — fica sempre so o processamento mais recente. `numero_pedido` sozinho nao basta como chave porque a numeracao e do sistema do cliente, podendo colidir entre CNPJs diferentes.

A pagina `/relatorios` (`templates/relatorios.html`) e um dashboard com tiles de resumo (pedidos no periodo, valor total em Pedido/Critica, % em Critica, Valor Liquido) e abas, cada uma um relatorio diferente sobre o mesmo historico, com filtros comuns (data inicio/fim, numero do pedido, CNPJ, produto), paginacao (10/15/30/35/50/100 registros por pagina) e exportacao Excel/PDF. O estado da consulta (aba + filtros + pagina) fica em `sessionStorage` e e restaurado ao voltar pra pagina (navegacao de volta no navegador) — ver o listener de `pageshow`.

O tile **Valor Liquido** e `valor_total_pedido` menos `valor_total_critica_liquida` (ambos agregados de `pedidos_historico`, calculados em `registrar_pedido_processado`) — essa segunda coluna e a soma da Critica **excluindo** os itens mantidos por divergencia de preco (ver secao 5.5/5.6): esses sao entregues 100% e so viram aviso, nao representam perda real, entao nao devem ser subtraidos de novo do que ja esta contado em `valor_total_pedido`. Bancos criados antes dessa coluna existir tem `valor_total_critica_liquida = NULL` nos registros antigos (migracao preguicosa, sem backfill retroativo — mesmo padrao do restante do historico).

As 8 abas sao so 8 entradas no registro `RELATORIOS_DISPONIVEIS` (`web_app.py`) — cada uma aponta para uma funcao `produtos_db.relatorio_*` (query SQL sobre `pedidos_historico`/`itens_historico`, reaproveitando o helper comum `_filtro_pedidos_historico` pros filtros de data/numero/CNPJ) e declara cabecalho/colunas; a rota de listagem (`GET /api/relatorios/<tipo>`) e a de exportacao (`GET /api/relatorios/<tipo>/exportar/<formato>`) sao genericas — adicionar um relatorio novo e so acrescentar uma entrada nesse dicionario e um botao de aba no HTML, nenhum codigo de rota novo:

1. **Critica** (`criticas`) — linha a linha dos itens cortados pra Critica.
2. **Pedidos** (`pedidos`) — um registro por pedido, com vendedor/condicao/totais.
3. **Clientes** (`clientes`) — agregado por cliente, ordenado por valor total pedido.
4. **Produtos** (`produtos`) — agregado por produto (Pedido+Critica juntos), ordenado por valor total movimentado.
5. **Motivos de Critica** (`motivos-critica`) — agregado pelo texto combinado do motivo (ex.: "Sem estoque / Divergencia de preco...").
6. **Produtos Mais Criticados** (`produtos-criticados`) — ranking especifico de Critica (nao Pedido+Critica junto como o item 4): vezes criticado e valor perdido, ordenado por valor perdido.
7. **Clientes - Taxa de Critica** (`clientes-taxa-critica`) — por cliente: total de pedidos, quantos geraram Critica, a taxa (%) e o valor perdido, ordenado pela taxa — destaca quem mais tem pedido cortado, nao só quem mais compra.
8. **Vendedores - Taxa de Critica** (`vendedores-taxa-critica`) — mesma ideia do item 7, agrupado por vendedor.

Exportacao: `openpyxl` pro Excel (`_gerar_xlsx_relatorio`, reaproveita `_ajustar_largura_colunas_pelo_cabecalho` ja usado pela planilha de pedido) e `reportlab` pro PDF (`relatorios_pdf.py::gerar_pdf_relatorio` — calcula largura de coluna pelo texto real via `stringWidth`, nao por contagem de caracteres, paisagem automatica quando ha muitas colunas, subtotais no fim da tabela, valores no padrao brasileiro sem depender do `locale` do sistema).

### Backup automatico do `produtos.db`

Como o `produtos.db` agora guarda, alem do cadastro, todo esse historico de pedidos (sem o qual os relatorios nao tem como ser reconstruidos), `produtos_db.fazer_backup_diario()` roda no startup da aplicacao (`web_app.py`) e faz uma copia por dia (no maximo) em `db_backups/` (dentro de `DADOS_DIR` — ver `app_paths.py`), usando a API de backup nativa do SQLite (`Connection.backup`, nao um simples copy de arquivo — produz uma copia consistente mesmo com o banco em uso). Mantem as ultimas 30 copias, apagando as mais antigas automaticamente. E so rede de seguranca: restaurar e manual (parar o app, copiar o backup desejado por cima de `produtos.db`).

## 12. Testes e versionamento

A suite automatizada e executada com:

```powershell
.\.venv\Scripts\python.exe -m pytest -q
```

As versoes compiladas sao mantidas em pastas separadas, por exemplo:

```text
dist_v1.0.0\ExportaPedido_v1.0.0\ExportaPedido_v1.0.0.exe
dist_v1.0.1\ExportaPedido_v1.0.1\ExportaPedido_v1.0.1.exe
```

Cada nova versao deve ser criada apos um backup do projeto. O diretorio `backups/` deve ser excluido da origem da copia para impedir backups recursivos.
