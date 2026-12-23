from salesforce.sync import (
    transformar_clientes,
    transformar_condicoes_pagamento,
    transformar_embalagens_produtos,
    transformar_produtos,
    transformar_vendedores,
)

PRODUTO_EXEMPLO_REAL = {
    "BRV_ContaFabricante__r": {"Name": "PROCTER & GAMBLE IND E COMERCIAL LTDA"},
    "BRV_EAN__c": "7500435011303",
    "ExternalId": "0502-ME0795430",
    "IsActive": False,
    "Name": "APB PRESTO3 MEN U.GRIP3",
    "PricebookEntries": {
        "done": True,
        "totalSize": 2,
        "records": [
            {"Pricebook2": {"Name": "TABELA GERAL (01)"}, "UnitPrice": 5.99},
            {"Pricebook2": {"Name": "TABELA VANGUARDA (10)"}, "UnitPrice": 5.99},
        ],
    },
    "ProductItems": {
        "done": True,
        "totalSize": 1,
        "records": [
            {"Location": {"Name": "RIO PIRANHAS - PI-VENDAS"}, "QuantityOnHand": 0},
        ],
    },
    "cgcloud__Units_of_Measure__r": {
        "done": True,
        "totalSize": 1,
        "records": [
            {"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": 12},
        ],
    },
}


def test_produto_com_duas_tabelas_gera_duas_linhas():
    linhas = transformar_produtos([PRODUTO_EXEMPLO_REAL])

    assert len(linhas) == 2
    assert {l["tabela_preco"] for l in linhas} == {"TABELA GERAL (01)", "TABELA VANGUARDA (10)"}
    for linha in linhas:
        assert linha["id_externo"] == "0502-ME0795430"
        assert linha["ean"] == "7500435011303"
        assert linha["nome_produto"] == "APB PRESTO3 MEN U.GRIP3"
        assert linha["conta_fabricante"] == "PROCTER & GAMBLE IND E COMERCIAL LTDA"
        assert linha["ativo"] is False
        assert linha["preco_unitario"] == 5.99
        assert linha["qtd_estoque"] == 0
        assert linha["local_deposito"] == "RIO PIRANHAS - PI-VENDAS"
        assert linha["embalagem"] == "CX"
        assert linha["qtd_embalagem"] == 12


def test_produto_sem_pricebook_entry_nao_gera_linha():
    produto = {**PRODUTO_EXEMPLO_REAL, "PricebookEntries": {"done": True, "totalSize": 0, "records": []}}

    assert transformar_produtos([produto]) == []


def test_produto_sem_external_id_e_ignorado():
    produto = {**PRODUTO_EXEMPLO_REAL, "ExternalId": None}

    assert transformar_produtos([produto]) == []


def test_produto_sem_conta_fabricante_relacionada():
    produto = {**PRODUTO_EXEMPLO_REAL, "BRV_ContaFabricante__r": None}

    linhas = transformar_produtos([produto])

    assert all(l["conta_fabricante"] is None for l in linhas)


def test_produto_sem_estoque_no_deposito_configurado():
    produto = {**PRODUTO_EXEMPLO_REAL, "ProductItems": {"done": True, "totalSize": 0, "records": []}}

    linhas = transformar_produtos([produto])

    assert all(l["qtd_estoque"] is None and l["local_deposito"] is None for l in linhas)


def test_produto_sem_unidade_de_medida_cx():
    produto = {**PRODUTO_EXEMPLO_REAL, "cgcloud__Units_of_Measure__r": {"done": True, "totalSize": 0, "records": []}}

    linhas = transformar_produtos([produto])

    assert all(l["embalagem"] is None and l["qtd_embalagem"] is None for l in linhas)


def test_lista_vazia_gera_lista_vazia():
    assert transformar_produtos([]) == []


def test_produto_com_multiplas_unidades_prefere_un_mesmo_sem_ser_a_primeira():
    # cgcloud__Units_of_Measure__r não tem ordem confiável vinda do Salesforce
    # (ver DOCUMENTACAO_TECNICA.md) — "UN" é a embalagem "principal" exibida
    # no cadastro mesmo quando vem depois de outras na subquery.
    produto = {
        **PRODUTO_EXEMPLO_REAL,
        "cgcloud__Units_of_Measure__r": {
            "done": True,
            "totalSize": 3,
            "records": [
                {"cgcloud__Unit_Type__c": "CT", "cgcloud__Pieces_per_Smallest_Unit__c": 6},
                {"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": 72},
                {"cgcloud__Unit_Type__c": "UN", "cgcloud__Pieces_per_Smallest_Unit__c": 1},
            ],
        },
    }

    linhas = transformar_produtos([produto])

    assert all(l["embalagem"] == "UN" and l["qtd_embalagem"] == 1 for l in linhas)


def test_produto_com_multiplas_unidades_sem_un_usa_a_primeira():
    produto = {
        **PRODUTO_EXEMPLO_REAL,
        "cgcloud__Units_of_Measure__r": {
            "done": True,
            "totalSize": 2,
            "records": [
                {"cgcloud__Unit_Type__c": "FD", "cgcloud__Pieces_per_Smallest_Unit__c": 24},
                {"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": 72},
            ],
        },
    }

    linhas = transformar_produtos([produto])

    assert all(l["embalagem"] == "FD" and l["qtd_embalagem"] == 24 for l in linhas)


# ------------------------------------------------------------
# transformar_embalagens_produtos
# ------------------------------------------------------------
def test_transformar_embalagens_produtos_achata_todas_as_unidades():
    produto = {
        "ExternalId": "0502-ME0761214",
        "cgcloud__Units_of_Measure__r": {
            "done": True,
            "totalSize": 3,
            "records": [
                {"cgcloud__Unit_Type__c": "CT", "cgcloud__Pieces_per_Smallest_Unit__c": 6},
                {"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": 72},
                {"cgcloud__Unit_Type__c": "UN", "cgcloud__Pieces_per_Smallest_Unit__c": 1},
            ],
        },
    }

    linhas = transformar_embalagens_produtos([produto])

    assert linhas == [
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "CT", "fator_conversao": 6},
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "CX", "fator_conversao": 72},
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "UN", "fator_conversao": 1},
    ]


def test_transformar_embalagens_produtos_ignora_registro_sem_fator():
    produto = {
        "ExternalId": "0502-ME0761214",
        "cgcloud__Units_of_Measure__r": {
            "done": True,
            "totalSize": 1,
            "records": [{"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": None}],
        },
    }

    assert transformar_embalagens_produtos([produto]) == []


def test_transformar_embalagens_produtos_ignora_produto_sem_external_id():
    produto = {
        "ExternalId": None,
        "cgcloud__Units_of_Measure__r": {
            "done": True,
            "totalSize": 1,
            "records": [{"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": 72}],
        },
    }

    assert transformar_embalagens_produtos([produto]) == []


def test_transformar_embalagens_produtos_sem_subquery_gera_lista_vazia():
    produto = {"ExternalId": "0502-ME0761214", "cgcloud__Units_of_Measure__r": None}

    assert transformar_embalagens_produtos([produto]) == []


def test_transformar_embalagens_produtos_lista_vazia():
    assert transformar_embalagens_produtos([]) == []


def test_transformar_embalagens_produtos_multiplos_produtos():
    produtos = [
        {
            "ExternalId": "0502-A",
            "cgcloud__Units_of_Measure__r": {
                "records": [{"cgcloud__Unit_Type__c": "UN", "cgcloud__Pieces_per_Smallest_Unit__c": 1}]
            },
        },
        {
            "ExternalId": "0502-B",
            "cgcloud__Units_of_Measure__r": {
                "records": [{"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": 50}]
            },
        },
    ]

    linhas = transformar_embalagens_produtos(produtos)

    assert {l["id_externo"] for l in linhas} == {"0502-A", "0502-B"}


def test_multiplos_produtos_combinam_linhas():
    outro_produto = {
        **PRODUTO_EXEMPLO_REAL,
        "ExternalId": "0502-OUTRO",
        "PricebookEntries": {
            "done": True,
            "totalSize": 1,
            "records": [{"Pricebook2": {"Name": "TABELA GERAL (01)"}, "UnitPrice": 10.0}],
        },
    }

    linhas = transformar_produtos([PRODUTO_EXEMPLO_REAL, outro_produto])

    assert len(linhas) == 3
    ids = {l["id_externo"] for l in linhas}
    assert ids == {"0502-ME0795430", "0502-OUTRO"}


# ------------------------------------------------------------
# transformar_clientes
# ------------------------------------------------------------
CONTA_EXEMPLO = {
    "BRV_CNPJ__c": "31838128002287",
    "BRV_CatalogoPrecos__r": {"Name": "TABELA GERAL (01)"},
}


def test_transformar_clientes_mapeia_cnpj_e_tabela():
    linhas = transformar_clientes([CONTA_EXEMPLO])

    assert linhas == [{"cnpj": "31838128002287", "tabela_preco": "TABELA GERAL (01)"}]


def test_transformar_clientes_ignora_conta_sem_cnpj():
    conta = {**CONTA_EXEMPLO, "BRV_CNPJ__c": None}
    assert transformar_clientes([conta]) == []


def test_transformar_clientes_ignora_conta_sem_catalogo():
    conta = {**CONTA_EXEMPLO, "BRV_CatalogoPrecos__r": None}
    assert transformar_clientes([conta]) == []


def test_transformar_clientes_lista_vazia():
    assert transformar_clientes([]) == []


def test_transformar_clientes_multiplas_contas():
    outra = {"BRV_CNPJ__c": "32267292000100", "BRV_CatalogoPrecos__r": {"Name": "TABELA VANGUARDA (10)"}}
    linhas = transformar_clientes([CONTA_EXEMPLO, outra])

    assert len(linhas) == 2
    assert {l["cnpj"] for l in linhas} == {"31838128002287", "32267292000100"}


# ------------------------------------------------------------
# transformar_vendedores
# ------------------------------------------------------------
VENDEDOR_EXEMPLO = {
    "BRV_CNPJ__c": "31838128002287",
    "cgcloud__Org_Unit__r": {"UserExternalId__c": "1025", "Name": "João da Silva"},
}


def test_transformar_vendedores_mapeia_cnpj_codigo_e_nome():
    linhas = transformar_vendedores([VENDEDOR_EXEMPLO])

    assert linhas == [{"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]


def test_transformar_vendedores_ignora_registro_sem_cnpj():
    registro = {**VENDEDOR_EXEMPLO, "BRV_CNPJ__c": None}
    assert transformar_vendedores([registro]) == []


def test_transformar_vendedores_ignora_registro_sem_org_unit():
    registro = {**VENDEDOR_EXEMPLO, "cgcloud__Org_Unit__r": None}
    assert transformar_vendedores([registro]) == []


def test_transformar_vendedores_ignora_registro_sem_codigo():
    registro = {**VENDEDOR_EXEMPLO, "cgcloud__Org_Unit__r": {"UserExternalId__c": None, "Name": "João da Silva"}}
    assert transformar_vendedores([registro]) == []


def test_transformar_vendedores_lista_vazia():
    assert transformar_vendedores([]) == []


def test_transformar_vendedores_multiplos_registros_mesmo_cliente():
    outro = {
        "BRV_CNPJ__c": "31838128002287",
        "cgcloud__Org_Unit__r": {"UserExternalId__c": "2050", "Name": "Maria Souza"},
    }
    linhas = transformar_vendedores([VENDEDOR_EXEMPLO, outro])

    assert len(linhas) == 2
    assert {l["codigo_vendedor"] for l in linhas} == {"1025", "2050"}


# ------------------------------------------------------------
# transformar_condicoes_pagamento
# ------------------------------------------------------------
CONDICAO_PAGAMENTO_EXEMPLO = {
    "Name": "001 - 28 dias",
    "BRV_Conta__r": {"BRV_CNPJ__c": "31838128002287"},
}


def test_transformar_condicoes_pagamento_mapeia_cnpj_e_plpag():
    linhas = transformar_condicoes_pagamento([CONDICAO_PAGAMENTO_EXEMPLO])

    assert linhas == [{"cnpj": "31838128002287", "plpag": "001 - 28 dias"}]


def test_transformar_condicoes_pagamento_ignora_registro_sem_conta():
    registro = {**CONDICAO_PAGAMENTO_EXEMPLO, "BRV_Conta__r": None}
    assert transformar_condicoes_pagamento([registro]) == []


def test_transformar_condicoes_pagamento_ignora_registro_sem_cnpj():
    registro = {**CONDICAO_PAGAMENTO_EXEMPLO, "BRV_Conta__r": {"BRV_CNPJ__c": None}}
    assert transformar_condicoes_pagamento([registro]) == []


def test_transformar_condicoes_pagamento_ignora_registro_sem_name():
    registro = {**CONDICAO_PAGAMENTO_EXEMPLO, "Name": None}
    assert transformar_condicoes_pagamento([registro]) == []


def test_transformar_condicoes_pagamento_lista_vazia():
    assert transformar_condicoes_pagamento([]) == []


def test_transformar_condicoes_pagamento_multiplas_por_cliente():
    outra = {"Name": "002 - 30 dias", "BRV_Conta__r": {"BRV_CNPJ__c": "31838128002287"}}
    linhas = transformar_condicoes_pagamento([CONDICAO_PAGAMENTO_EXEMPLO, outra])

    assert len(linhas) == 2
    assert {l["plpag"] for l in linhas} == {"001 - 28 dias", "002 - 30 dias"}
