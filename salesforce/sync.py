"""Transforma o resultado da SOQL de produtos (salesforce.queries.QUERY_PRODUTOS_SINCRONIZACAO)
em linhas prontas para produtos_db.importar_produtos_normalizados.

Um registro de Product2 pode gerar várias linhas — uma por PricebookEntry
(uma por tabela de preço), já que produtos.db usa (id_externo, tabela_preco)
como chave primária. Produto sem nenhuma PricebookEntry válida não gera
linha nenhuma: sem tabela de preço não há como decidir qual preço usar, e
essa é a mesma regra já aplicada ao fluxo de importação por planilha (linha
sem id_externo/tabela_preco é ignorada).
"""


def _primeiro_registro(campo_subquery):
    """Extrai o primeiro registro de um resultado de subquery aninhada da API
    de Query (formato {"done": bool, "records": [...], "totalSize": int}),
    ou None se a subquery não trouxe nenhum registro.
    """
    if not campo_subquery:
        return None
    registros = campo_subquery.get("records") or []
    return registros[0] if registros else None


def _registros_subquery(campo_subquery):
    """Todos os registros de uma subquery aninhada (ver _primeiro_registro),
    ou lista vazia se não trouxe nenhum.
    """
    if not campo_subquery:
        return []
    return campo_subquery.get("records") or []


def _unidade_preferida(registros_unidade):
    """Entre as unidades de medida de um produto, prefere "UN" quando
    existir — é sempre a embalagem "principal" exibida no cadastro (colunas
    `embalagem`/`qtd_embalagem` de produtos.db), decisão de negócio:
    o pedido do cliente é sempre em unidade, então "UN" é o dado mais
    relevante pra mostrar quando só cabe UM valor. Sem "UN" entre as
    opções, cai pro primeiro registro que vier (mesmo comportamento de
    antes, quando só existia essa opção).
    """
    if not registros_unidade:
        return None
    for registro in registros_unidade:
        if registro.get("cgcloud__Unit_Type__c") == "UN":
            return registro
    return registros_unidade[0]


def transformar_produtos(registros_salesforce: list[dict]) -> list[dict]:
    """Achata os registros de Product2 (com subqueries aninhadas) em linhas
    no formato esperado por produtos_db.importar_produtos_normalizados.
    """
    linhas = []

    for produto in registros_salesforce:
        id_externo = produto.get("ExternalId")
        if not id_externo:
            continue

        conta_fabricante_rel = produto.get("BRV_ContaFabricante__r")
        conta_fabricante = conta_fabricante_rel.get("Name") if conta_fabricante_rel else None

        unidade = _unidade_preferida(_registros_subquery(produto.get("cgcloud__Units_of_Measure__r")))
        embalagem = unidade.get("cgcloud__Unit_Type__c") if unidade else None
        qtd_embalagem = unidade.get("cgcloud__Pieces_per_Smallest_Unit__c") if unidade else None

        item_estoque = _primeiro_registro(produto.get("ProductItems"))
        qtd_estoque = item_estoque.get("QuantityOnHand") if item_estoque else None
        local_rel = item_estoque.get("Location") if item_estoque else None
        local_deposito = local_rel.get("Name") if local_rel else None

        precos = ((produto.get("PricebookEntries") or {}).get("records")) or []
        for entrada_preco in precos:
            pricebook = entrada_preco.get("Pricebook2") or {}
            tabela_preco = pricebook.get("Name")
            if not tabela_preco:
                continue

            linhas.append(
                {
                    "id_externo": id_externo,
                    "tabela_preco": tabela_preco,
                    "ean": produto.get("BRV_EAN__c"),
                    "nome_produto": produto.get("Name"),
                    "conta_fabricante": conta_fabricante,
                    "embalagem": embalagem,
                    "qtd_embalagem": qtd_embalagem,
                    "preco_unitario": entrada_preco.get("UnitPrice"),
                    "qtd_estoque": qtd_estoque,
                    "ativo": produto.get("IsActive"),
                    "local_deposito": local_deposito,
                }
            )

    return linhas


def transformar_embalagens_produtos(registros_salesforce: list[dict]) -> list[dict]:
    """Achata TODAS as unidades de medida de cada Product2 (não só a
    preferida usada em `transformar_produtos`) em linhas prontas para
    produtos_db.importar_embalagens_produtos — um produto pode vender em
    vários tipos de embalagem (CT, CX, UN, DZ...), usados por
    `pedido_parser.escolher_embalagem_exportacao` pra decidir a
    Emb/Quantidade da planilha de Pedido quando o produto não vende em UN.

    Registro sem `cgcloud__Pieces_per_Smallest_Unit__c` é ignorado — sem o
    fator de conversão não há o que gravar.
    """
    linhas = []

    for produto in registros_salesforce:
        id_externo = produto.get("ExternalId")
        if not id_externo:
            continue

        for unidade in _registros_subquery(produto.get("cgcloud__Units_of_Measure__r")):
            tipo_embalagem = unidade.get("cgcloud__Unit_Type__c")
            fator_conversao = unidade.get("cgcloud__Pieces_per_Smallest_Unit__c")
            if not tipo_embalagem or fator_conversao is None:
                continue

            linhas.append(
                {
                    "id_externo": id_externo,
                    "tipo_embalagem": tipo_embalagem,
                    "fator_conversao": fator_conversao,
                }
            )

    return linhas


def transformar_clientes(registros_salesforce: list[dict]) -> list[dict]:
    """Achata os registros de Account (salesforce.queries.QUERY_CLIENTES_SINCRONIZACAO)
    em linhas prontas para produtos_db.importar_clientes_normalizados.

    Conta sem catálogo de preços associado (BRV_CatalogoPrecos__r nulo) é
    ignorada: sem tabela de preço não há o que gravar em
    clientes_tabela_preco.
    """
    linhas = []

    for conta in registros_salesforce:
        cnpj = conta.get("BRV_CNPJ__c")
        if not cnpj:
            continue

        catalogo = conta.get("BRV_CatalogoPrecos__r")
        tabela_preco = catalogo.get("Name") if catalogo else None
        if not tabela_preco:
            continue

        linhas.append({"cnpj": cnpj, "tabela_preco": tabela_preco})

    return linhas


def transformar_vendedores(registros_salesforce: list[dict]) -> list[dict]:
    """Achata os registros de cgcloud__Account_Org_Unit__c
    (salesforce.queries.QUERY_VENDEDORES_SINCRONIZACAO) em linhas prontas
    para produtos_db.importar_vendedores_normalizados.

    Registro sem CNPJ ou sem o vendedor (Org Unit) relacionado é ignorado —
    sem os dois não há o que gravar em vendedores_cliente.
    """
    linhas = []

    for registro in registros_salesforce:
        cnpj = registro.get("BRV_CNPJ__c")
        if not cnpj:
            continue

        org_unit = registro.get("cgcloud__Org_Unit__r") or {}
        codigo_vendedor = org_unit.get("UserExternalId__c")
        nome_vendedor = org_unit.get("Name")
        if not codigo_vendedor:
            continue

        linhas.append({"cnpj": cnpj, "codigo_vendedor": codigo_vendedor, "nome_vendedor": nome_vendedor})

    return linhas


def transformar_condicoes_pagamento(registros_salesforce: list[dict]) -> list[dict]:
    """Achata os registros de BRV_CondicaoPagamentoCliente__c
    (salesforce.queries.QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO) em linhas
    prontas para produtos_db.importar_condicoes_pagamento_normalizadas.

    "Name" é o próprio valor da condição de pagamento (plpag) — sem
    separação entre código e descrição (ver queries.py). Registro sem CNPJ
    ou sem Name é ignorado.
    """
    linhas = []

    for registro in registros_salesforce:
        conta_rel = registro.get("BRV_Conta__r") or {}
        cnpj = conta_rel.get("BRV_CNPJ__c")
        plpag = registro.get("Name")
        if not cnpj or not plpag:
            continue

        linhas.append({"cnpj": cnpj, "plpag": plpag})

    return linhas
