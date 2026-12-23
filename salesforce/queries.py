"""Consultas SOQL usadas pela integração Salesforce.

Centraliza o texto das consultas num só lugar em Python. A extensão do
navegador é genérica (só recebe um "soql" pronto e executa) e o JavaScript
da aplicação nunca deve embutir SOQL diretamente — ele busca o texto daqui
via GET /api/salesforce/status.
"""
import app_paths

# Arquivo de texto simples com a consulta de sincronização em uso, caso
# tenha sido editada em /cadastro. Se não existir, vale a constante
# QUERY_PRODUTOS_SINCRONIZACAO abaixo (padrão de fábrica).
QUERY_PRODUTOS_PATH = app_paths.DADOS_DIR / "query_produtos_sincronizacao.txt"

# Mesma ideia, para a consulta de clientes (ver QUERY_CLIENTES_SINCRONIZACAO
# mais abaixo).
QUERY_CLIENTES_PATH = app_paths.DADOS_DIR / "query_clientes_sincronizacao.txt"

# Mesma ideia, para a consulta de vendedores por cliente (ver
# QUERY_VENDEDORES_SINCRONIZACAO mais abaixo).
QUERY_VENDEDORES_PATH = app_paths.DADOS_DIR / "query_vendedores_sincronizacao.txt"

# Mesma ideia, para a consulta de condições de pagamento por cliente (ver
# QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO mais abaixo).
QUERY_CONDICOES_PAGAMENTO_PATH = app_paths.DADOS_DIR / "query_condicoes_pagamento_sincronizacao.txt"

# Consulta mínima usada só para provar a comunicação (Fase 1/2).
QUERY_TESTE_PRODUTOS = "SELECT Id, Name FROM Product2 LIMIT 10"

# Consulta real do cadastro de produtos, com join via subqueries em
# PricebookEntries, ProductItems e Units of Measure. Testada e validada
# contra o org de produção (9668 produtos, paginação confirmada em
# salesforce_connector/background.js). Traz TODAS as unidades de medida de
# cada produto (CT, CX, UN, DZ...) — não só CX — usadas por
# produtos_db.produtos_embalagens / pedido_parser.escolher_embalagem_exportacao
# pra decidir a Emb/Quantidade exportada quando o produto não vende em UN.
# Serve como padrão de fábrica — a consulta em uso de fato pode ter sido
# editada via /cadastro e fica em QUERY_PRODUTOS_PATH; use
# obter_query_produtos() para ler a atual.
QUERY_PRODUTOS_SINCRONIZACAO = """
SELECT
    Name,
    BRV_EAN__c,
    ExternalId,
    Product2.BRV_ContaFabricante__r.Name,
    Product2.IsActive,
    (
        SELECT
            UnitPrice,
            Pricebook2.Name
        FROM PricebookEntries
        WHERE Pricebook2.id in ('01sNp0000005W45IAE','01sNp0000005W5hIAE','01sNp00000107k5IAA','01sN5000005SziVIAS')
        AND Pricebook2.Name != null
        AND UnitPrice <> NULL
    ),
    (
        SELECT
            QuantityOnHand,
            Location.Name
        FROM ProductItems
        WHERE Location.Name = 'RIO PIRANHAS - PI-VENDAS'
    ),
    (
        SELECT
            cgcloud__Unit_Type__c,
            cgcloud__Pieces_per_Smallest_Unit__c
        FROM cgcloud__Units_of_Measure__r
    )
FROM Product2
WHERE ExternalId LIKE '0502%'
AND Id IN (
 SELECT Product2Id
    FROM PricebookEntry
    WHERE Pricebook2.Id IN (
        '01sNp0000005W45IAE',
        '01sNp0000005W5hIAE',
        '01sNp00000107k5IAA',
        '01sN5000005SziVIAS'
    )
)
""".strip()


def obter_query_produtos() -> str:
    """Consulta de sincronização em uso: a editada em /cadastro (se houver
    e não estiver vazia), senão o padrão de fábrica acima.
    """
    if QUERY_PRODUTOS_PATH.exists():
        texto = QUERY_PRODUTOS_PATH.read_text(encoding="utf-8").strip()
        if texto:
            return texto
    return QUERY_PRODUTOS_SINCRONIZACAO


def salvar_query_produtos(soql: str) -> None:
    """Grava uma consulta customizada, usada a partir da próxima chamada a
    obter_query_produtos(). Levanta ValueError se vazia — nunca grava uma
    consulta em branco (deixaria a sincronização sem SOQL nenhuma).
    """
    texto = (soql or "").strip()
    if not texto:
        raise ValueError("A consulta SOQL não pode ficar vazia.")
    QUERY_PRODUTOS_PATH.write_text(texto, encoding="utf-8")


def restaurar_query_padrao() -> str:
    """Remove a consulta customizada, voltando ao padrão de fábrica. Retorna
    o texto do padrão para a chamadora não precisar importar a constante.
    """
    if QUERY_PRODUTOS_PATH.exists():
        QUERY_PRODUTOS_PATH.unlink()
    return QUERY_PRODUTOS_SINCRONIZACAO


# Consulta da relação CNPJ -> tabela de preço (Account.BRV_CNPJ__c e o
# catálogo de preços associado). Alimenta clientes_tabela_preco, a mesma
# tabela já usada pela importação por planilha em /cadastro/clientes. Serve
# como padrão de fábrica — a consulta em uso de fato pode ter sido editada
# via /cadastro e fica em QUERY_CLIENTES_PATH; use obter_query_clientes()
# para ler a atual.
QUERY_CLIENTES_SINCRONIZACAO = """
SELECT
    BRV_CNPJ__c,
    BRV_CatalogoPrecos__r.Name
FROM Account
WHERE Organization__c = '0502'
AND (BRV_CNPJ__c LIKE '31838128%' OR BRV_CNPJ__c LIKE '32267292%')
""".strip()


def obter_query_clientes() -> str:
    """Consulta de clientes em uso: a editada em /cadastro (se houver e não
    estiver vazia), senão o padrão de fábrica acima.
    """
    if QUERY_CLIENTES_PATH.exists():
        texto = QUERY_CLIENTES_PATH.read_text(encoding="utf-8").strip()
        if texto:
            return texto
    return QUERY_CLIENTES_SINCRONIZACAO


def salvar_query_clientes(soql: str) -> None:
    """Grava uma consulta de clientes customizada. Levanta ValueError se
    vazia — nunca grava uma consulta em branco.
    """
    texto = (soql or "").strip()
    if not texto:
        raise ValueError("A consulta SOQL não pode ficar vazia.")
    QUERY_CLIENTES_PATH.write_text(texto, encoding="utf-8")


def restaurar_query_clientes_padrao() -> str:
    """Remove a consulta de clientes customizada, voltando ao padrão de
    fábrica. Retorna o texto do padrão.
    """
    if QUERY_CLIENTES_PATH.exists():
        QUERY_CLIENTES_PATH.unlink()
    return QUERY_CLIENTES_SINCRONIZACAO


# Consulta dos vendedores vinculados a cada cliente (cgcloud__Account_Org_Unit__c,
# junção entre Account e a unidade organizacional/vendedor). Um cliente pode
# aparecer em várias linhas (vários vendedores). Alimenta vendedores_cliente.
# Serve como padrão de fábrica — a consulta em uso de fato pode ter sido
# editada via /cadastro e fica em QUERY_VENDEDORES_PATH; use
# obter_query_vendedores() para ler a atual.
QUERY_VENDEDORES_SINCRONIZACAO = """
SELECT
BRV_CNPJ__c,
cgcloud__Org_Unit__r.UserExternalId__c,
cgcloud__Org_Unit__r.Name
FROM cgcloud__Account_Org_Unit__c
WHERE BRV_Carteira__r.Organization__c = '0502'
and Supervisor__c !=' '
and cgcloud__Org_Unit__r.Name <> null
and BRV_Carteira__r.Name not in (
    'COLGATE - Sortimento Faixa 5 e 6',
    'COLGATE - Sortimento Faixa 1 a 3',
    'COLGATE - Sortimento Faixa 4'
)
and cgcloud__Org_Unit__r.UserExternalId__c in ('001251','2161','2163')
ORDER BY  BRV_CNPJ__c
""".strip()


def obter_query_vendedores() -> str:
    """Consulta de vendedores em uso: a editada em /cadastro (se houver e
    não estiver vazia), senão o padrão de fábrica acima.
    """
    if QUERY_VENDEDORES_PATH.exists():
        texto = QUERY_VENDEDORES_PATH.read_text(encoding="utf-8").strip()
        if texto:
            return texto
    return QUERY_VENDEDORES_SINCRONIZACAO


def salvar_query_vendedores(soql: str) -> None:
    """Grava uma consulta de vendedores customizada. Levanta ValueError se
    vazia — nunca grava uma consulta em branco.
    """
    texto = (soql or "").strip()
    if not texto:
        raise ValueError("A consulta SOQL não pode ficar vazia.")
    QUERY_VENDEDORES_PATH.write_text(texto, encoding="utf-8")


def restaurar_query_vendedores_padrao() -> str:
    """Remove a consulta de vendedores customizada, voltando ao padrão de
    fábrica. Retorna o texto do padrão.
    """
    if QUERY_VENDEDORES_PATH.exists():
        QUERY_VENDEDORES_PATH.unlink()
    return QUERY_VENDEDORES_SINCRONIZACAO


# Consulta das condições de pagamento disponíveis para cada cliente
# (BRV_CondicaoPagamentoCliente__c, relacionada à Account via BRV_Conta__r).
# Um cliente pode aparecer em várias linhas (várias condições). O campo
# "Name" é o próprio valor da condição (plpag) — sem separação entre código
# e descrição, é gravado como veio tanto no seletor do modal quanto na
# coluna "Condição de Pagamento" da planilha. Alimenta
# condicoes_pagamento_cliente. Serve como padrão de fábrica — a consulta em
# uso de fato pode ter sido editada via /cadastro e fica em
# QUERY_CONDICOES_PAGAMENTO_PATH; use obter_query_condicoes_pagamento() para
# ler a atual.
QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO = """
select BRV_Conta__r.BRV_CNPJ__c,name from BRV_CondicaoPagamentoCliente__c  where BRV_Conta__r.Organization__c ='0502' and BRV_Status__c = 'Ativo' and (BRV_Conta__r.BRV_CNPJ__c  LIKE '31838128%' OR BRV_Conta__r.BRV_CNPJ__c LIKE '32267292%')
""".strip()


def obter_query_condicoes_pagamento() -> str:
    """Consulta de condições de pagamento em uso: a editada em /cadastro
    (se houver e não estiver vazia), senão o padrão de fábrica acima.
    """
    if QUERY_CONDICOES_PAGAMENTO_PATH.exists():
        texto = QUERY_CONDICOES_PAGAMENTO_PATH.read_text(encoding="utf-8").strip()
        if texto:
            return texto
    return QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO


def salvar_query_condicoes_pagamento(soql: str) -> None:
    """Grava uma consulta de condições de pagamento customizada. Levanta
    ValueError se vazia — nunca grava uma consulta em branco.
    """
    texto = (soql or "").strip()
    if not texto:
        raise ValueError("A consulta SOQL não pode ficar vazia.")
    QUERY_CONDICOES_PAGAMENTO_PATH.write_text(texto, encoding="utf-8")


def restaurar_query_condicoes_pagamento_padrao() -> str:
    """Remove a consulta de condições de pagamento customizada, voltando ao
    padrão de fábrica. Retorna o texto do padrão.
    """
    if QUERY_CONDICOES_PAGAMENTO_PATH.exists():
        QUERY_CONDICOES_PAGAMENTO_PATH.unlink()
    return QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO
