import pytest

from salesforce import config as salesforce_config
from salesforce import queries as sf_queries
from salesforce.queries import (
    QUERY_CLIENTES_SINCRONIZACAO,
    QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO,
    QUERY_PRODUTOS_SINCRONIZACAO,
    QUERY_VENDEDORES_SINCRONIZACAO,
)
import produtos_db
import web_app


def _cliente():
    return web_app.app.test_client()


@pytest.fixture()
def query_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "query_produtos_sincronizacao.txt"
    monkeypatch.setattr(sf_queries, "QUERY_PRODUTOS_PATH", caminho)
    return caminho


@pytest.fixture()
def query_clientes_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "query_clientes_sincronizacao.txt"
    monkeypatch.setattr(sf_queries, "QUERY_CLIENTES_PATH", caminho)
    return caminho


@pytest.fixture()
def query_vendedores_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "query_vendedores_sincronizacao.txt"
    monkeypatch.setattr(sf_queries, "QUERY_VENDEDORES_PATH", caminho)
    return caminho


@pytest.fixture()
def query_condicoes_pagamento_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "query_condicoes_pagamento_sincronizacao.txt"
    monkeypatch.setattr(sf_queries, "QUERY_CONDICOES_PAGAMENTO_PATH", caminho)
    return caminho


@pytest.fixture()
def extension_id_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "salesforce_extension_id.txt"
    monkeypatch.setattr(salesforce_config, "EXTENSION_ID_PATH", caminho)
    monkeypatch.setattr(salesforce_config, "SALESFORCE_EXTENSION_ID", "")
    return caminho


# ------------------------------------------------------------
# GET /api/salesforce/status
# ------------------------------------------------------------
def test_status_nao_configurado_quando_extension_id_vazio(
    query_path_temporario,
    query_clientes_path_temporario,
    query_vendedores_path_temporario,
    query_condicoes_pagamento_path_temporario,
    extension_id_path_temporario,
):
    resposta = _cliente().get("/api/salesforce/status")

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["configured"] is False
    assert corpo["extensionId"] is None
    assert corpo["testQuery"] == "SELECT Id, Name FROM Product2 LIMIT 10"
    assert corpo["syncQuery"] == QUERY_PRODUTOS_SINCRONIZACAO
    assert corpo["clientesQuery"] == QUERY_CLIENTES_SINCRONIZACAO
    assert corpo["vendedoresQuery"] == QUERY_VENDEDORES_SINCRONIZACAO
    assert corpo["condicoesPagamentoQuery"] == QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO


def test_status_configurado_quando_extension_id_presente(extension_id_path_temporario):
    extension_id_path_temporario.write_text("abcdefghijklmnopabcdefghijklmnop", encoding="utf-8")

    resposta = _cliente().get("/api/salesforce/status")

    corpo = resposta.get_json()
    assert corpo["configured"] is True
    assert corpo["extensionId"] == "abcdefghijklmnopabcdefghijklmnop"


# ------------------------------------------------------------
# POST /api/salesforce/extension-id
# ------------------------------------------------------------
def test_salvar_extension_id_grava_e_reflete_no_status(extension_id_path_temporario):
    resposta = _cliente().post("/api/salesforce/extension-id", json={"extensionId": "ifmnoljhkglifdfknddggeccmpbfahho"})

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["extensionId"] == "ifmnoljhkglifdfknddggeccmpbfahho"

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["configured"] is True
    assert status["extensionId"] == "ifmnoljhkglifdfknddggeccmpbfahho"


def test_salvar_extension_id_remove_espacos_nas_bordas(extension_id_path_temporario):
    resposta = _cliente().post("/api/salesforce/extension-id", json={"extensionId": "  abcdefghijklmnopabcdefghijklmnop  "})

    assert resposta.get_json()["extensionId"] == "abcdefghijklmnopabcdefghijklmnop"


def test_salvar_extension_id_vazio_rejeitado(extension_id_path_temporario):
    resposta = _cliente().post("/api/salesforce/extension-id", json={"extensionId": "   "})

    assert resposta.status_code == 400
    corpo = resposta.get_json()
    assert corpo["success"] is False
    assert corpo["error"]["code"] == "INVALID_REQUEST"


def test_salvar_extension_id_sem_corpo_rejeitado(extension_id_path_temporario):
    resposta = _cliente().post("/api/salesforce/extension-id", json={})

    assert resposta.status_code == 400


# ------------------------------------------------------------
# POST /api/salesforce/test-query
# ------------------------------------------------------------
def test_test_query_aceita_resultado_valido():
    resposta = _cliente().post(
        "/api/salesforce/test-query",
        json={
            "success": True,
            "records": [{"Id": "01t000000000001AAA", "Name": "Produto A"}],
        },
    )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["count"] == 1
    assert corpo["records"][0]["Name"] == "Produto A"


def test_test_query_aceita_lista_vazia():
    resposta = _cliente().post(
        "/api/salesforce/test-query",
        json={"success": True, "records": []},
    )

    assert resposta.status_code == 200
    assert resposta.get_json()["count"] == 0


def test_test_query_repassa_erro_da_extensao():
    resposta = _cliente().post(
        "/api/salesforce/test-query",
        json={
            "success": False,
            "error": {"code": "SALESFORCE_TAB_NOT_FOUND", "message": "Nenhuma aba encontrada."},
        },
    )

    assert resposta.status_code == 400
    corpo = resposta.get_json()
    assert corpo["success"] is False
    assert corpo["error"]["code"] == "SALESFORCE_TAB_NOT_FOUND"


def test_test_query_rejeita_corpo_sem_records():
    resposta = _cliente().post("/api/salesforce/test-query", json={"success": True})

    assert resposta.status_code == 400
    corpo = resposta.get_json()
    assert corpo["success"] is False
    assert corpo["error"]["code"] == "INVALID_REQUEST"


def test_test_query_rejeita_corpo_vazio():
    resposta = _cliente().post("/api/salesforce/test-query", json={})

    assert resposta.status_code == 400
    assert resposta.get_json()["success"] is False


# ------------------------------------------------------------
# POST /api/salesforce/sync-products
# ------------------------------------------------------------
REGISTRO_PRODUTO_SALESFORCE = {
    "BRV_ContaFabricante__r": {"Name": "FABRICANTE X"},
    "BRV_EAN__c": "7500435011303",
    "ExternalId": "0502-ME0001",
    "IsActive": True,
    "Name": "PRODUTO TESTE",
    "PricebookEntries": {
        "done": True,
        "totalSize": 1,
        "records": [{"Pricebook2": {"Name": "TABELA GERAL (01)"}, "UnitPrice": 9.9}],
    },
    "ProductItems": {
        "done": True,
        "totalSize": 1,
        "records": [{"Location": {"Name": "DEP CENTRAL"}, "QuantityOnHand": 5}],
    },
    "cgcloud__Units_of_Measure__r": {
        "done": True,
        "totalSize": 1,
        "records": [{"cgcloud__Unit_Type__c": "CX", "cgcloud__Pieces_per_Smallest_Unit__c": 12}],
    },
}


# ------------------------------------------------------------
# POST /api/salesforce/preview-products
# ------------------------------------------------------------
def test_preview_products_nao_grava_e_retorna_linhas(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/preview-products",
        json={"success": True, "records": [REGISTRO_PRODUTO_SALESFORCE]},
    )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["totalProdutosSalesforce"] == 1
    assert corpo["totalLinhas"] == 1
    assert corpo["linhas"][0]["id_externo"] == "0502-ME0001"
    assert corpo["linhas"][0]["tabela_preco"] == "TABELA GERAL (01)"
    assert corpo["linhas"][0]["preco_unitario"] == 9.9

    # não deve ter tocado o banco de produtos
    assert produtos_db.cadastro_disponivel() is False


def test_preview_products_repassa_erro_da_extensao():
    resposta = _cliente().post(
        "/api/salesforce/preview-products",
        json={"success": False, "error": {"code": "SALESFORCE_TAB_NOT_FOUND", "message": "..."}},
    )

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "SALESFORCE_TAB_NOT_FOUND"


def test_preview_products_rejeita_corpo_sem_records():
    resposta = _cliente().post("/api/salesforce/preview-products", json={"success": True})

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "INVALID_REQUEST"


def test_sync_products_grava_no_banco(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-products",
        json={"success": True, "records": [REGISTRO_PRODUTO_SALESFORCE]},
    )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["totalProdutosSalesforce"] == 1
    assert corpo["totalLinhasGravadas"] == 1

    resultado = produtos_db.resolver_itens([{"produto": "0502-ME0001", "ean": ""}], cnpj_cliente="")
    assert resultado[0] == {"encontrado": True, "ativo": True, "estoque": 5}
    assert produtos_db.cadastro_produtos_desatualizado() is False


def test_sync_products_repassa_erro_da_extensao(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-products",
        json={"success": False, "error": {"code": "SALESFORCE_NOT_AUTHENTICATED", "message": "..."}},
    )

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "SALESFORCE_NOT_AUTHENTICATED"
    assert produtos_db.cadastro_disponivel() is False


def test_sync_products_rejeita_corpo_sem_records(db_temporario):
    resposta = _cliente().post("/api/salesforce/sync-products", json={"success": True})

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "INVALID_REQUEST"
    assert produtos_db.cadastro_disponivel() is False


def test_sync_products_produto_sem_pricebook_nao_grava_linha(db_temporario):
    registro = {**REGISTRO_PRODUTO_SALESFORCE, "PricebookEntries": {"done": True, "totalSize": 0, "records": []}}

    resposta = _cliente().post(
        "/api/salesforce/sync-products",
        json={"success": True, "records": [registro]},
    )

    corpo = resposta.get_json()
    assert corpo["totalProdutosSalesforce"] == 1
    assert corpo["totalLinhasGravadas"] == 0


# ------------------------------------------------------------
# POST /api/salesforce/sync-clients
# ------------------------------------------------------------
REGISTRO_CONTA_SALESFORCE = {
    "BRV_CNPJ__c": "31838128002287",
    "BRV_CatalogoPrecos__r": {"Name": "TABELA GERAL (01)"},
}


def test_sync_clients_grava_no_banco(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-clients",
        json={"success": True, "records": [REGISTRO_CONTA_SALESFORCE]},
    )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["totalContasSalesforce"] == 1
    assert corpo["totalLinhasGravadas"] == 1

    with produtos_db._conectar() as conn:
        linha = conn.execute(
            "SELECT tabela_preco FROM clientes_tabela_preco WHERE cnpj = ?", ("31838128002287",)
        ).fetchone()
    assert linha is not None
    assert linha[0] == "TABELA GERAL (01)"


def test_sync_clients_repassa_erro_da_extensao(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-clients",
        json={"success": False, "error": {"code": "SALESFORCE_TAB_NOT_FOUND", "message": "..."}},
    )

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "SALESFORCE_TAB_NOT_FOUND"


def test_sync_clients_rejeita_corpo_sem_records(db_temporario):
    resposta = _cliente().post("/api/salesforce/sync-clients", json={"success": True})

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "INVALID_REQUEST"


def test_sync_clients_conta_sem_catalogo_nao_grava_linha(db_temporario):
    registro = {**REGISTRO_CONTA_SALESFORCE, "BRV_CatalogoPrecos__r": None}

    resposta = _cliente().post(
        "/api/salesforce/sync-clients",
        json={"success": True, "records": [registro]},
    )

    corpo = resposta.get_json()
    assert corpo["totalContasSalesforce"] == 1
    assert corpo["totalLinhasGravadas"] == 0


# ------------------------------------------------------------
# POST /api/salesforce/query e /api/salesforce/query/reset
# ------------------------------------------------------------
def test_atualizar_query_salva_e_reflete_no_status(query_path_temporario):
    resposta = _cliente().post("/api/salesforce/query", json={"soql": "SELECT Id FROM Product2 LIMIT 1"})

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["syncQuery"] == "SELECT Id FROM Product2 LIMIT 1"

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["syncQuery"] == "SELECT Id FROM Product2 LIMIT 1"


def test_atualizar_query_vazia_rejeitada(query_path_temporario):
    resposta = _cliente().post("/api/salesforce/query", json={"soql": "   "})

    assert resposta.status_code == 400
    corpo = resposta.get_json()
    assert corpo["success"] is False
    assert corpo["error"]["code"] == "INVALID_REQUEST"


def test_atualizar_query_sem_corpo_rejeitada(query_path_temporario):
    resposta = _cliente().post("/api/salesforce/query", json={})

    assert resposta.status_code == 400


def test_restaurar_query_volta_ao_padrao(query_path_temporario):
    _cliente().post("/api/salesforce/query", json={"soql": "SELECT Id FROM Product2 LIMIT 1"})

    resposta = _cliente().post("/api/salesforce/query/reset")

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["syncQuery"] == QUERY_PRODUTOS_SINCRONIZACAO

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["syncQuery"] == QUERY_PRODUTOS_SINCRONIZACAO


# ------------------------------------------------------------
# POST /api/salesforce/query-clientes e /api/salesforce/query-clientes/reset
# ------------------------------------------------------------
def test_atualizar_query_clientes_salva_e_reflete_no_status(query_clientes_path_temporario):
    resposta = _cliente().post("/api/salesforce/query-clientes", json={"soql": "SELECT Id FROM Account LIMIT 1"})

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["clientesQuery"] == "SELECT Id FROM Account LIMIT 1"

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["clientesQuery"] == "SELECT Id FROM Account LIMIT 1"


def test_atualizar_query_clientes_vazia_rejeitada(query_clientes_path_temporario):
    resposta = _cliente().post("/api/salesforce/query-clientes", json={"soql": "   "})

    assert resposta.status_code == 400
    corpo = resposta.get_json()
    assert corpo["success"] is False
    assert corpo["error"]["code"] == "INVALID_REQUEST"


def test_atualizar_query_clientes_sem_corpo_rejeitada(query_clientes_path_temporario):
    resposta = _cliente().post("/api/salesforce/query-clientes", json={})

    assert resposta.status_code == 400


def test_restaurar_query_clientes_volta_ao_padrao(query_clientes_path_temporario):
    _cliente().post("/api/salesforce/query-clientes", json={"soql": "SELECT Id FROM Account LIMIT 1"})

    resposta = _cliente().post("/api/salesforce/query-clientes/reset")

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["clientesQuery"] == QUERY_CLIENTES_SINCRONIZACAO

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["clientesQuery"] == QUERY_CLIENTES_SINCRONIZACAO


def test_query_produtos_e_clientes_nao_se_misturam(query_path_temporario, query_clientes_path_temporario):
    _cliente().post("/api/salesforce/query", json={"soql": "SELECT Id FROM Product2"})
    _cliente().post("/api/salesforce/query-clientes", json={"soql": "SELECT Id FROM Account"})

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["syncQuery"] == "SELECT Id FROM Product2"
    assert status["clientesQuery"] == "SELECT Id FROM Account"


# ------------------------------------------------------------
# POST /api/salesforce/sync-sellers
# ------------------------------------------------------------
REGISTRO_VENDEDOR_SALESFORCE = {
    "BRV_CNPJ__c": "31838128002287",
    "cgcloud__Org_Unit__r": {"UserExternalId__c": "1025", "Name": "João da Silva"},
}


def test_sync_sellers_grava_no_banco(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-sellers",
        json={"success": True, "records": [REGISTRO_VENDEDOR_SALESFORCE]},
    )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["totalRegistrosSalesforce"] == 1
    assert corpo["totalLinhasGravadas"] == 1

    assert produtos_db.listar_vendedores("31838128002287") == [
        {"codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}
    ]


def test_sync_sellers_repassa_erro_da_extensao(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-sellers",
        json={"success": False, "error": {"code": "SALESFORCE_TAB_NOT_FOUND", "message": "..."}},
    )

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "SALESFORCE_TAB_NOT_FOUND"


def test_sync_sellers_rejeita_corpo_sem_records(db_temporario):
    resposta = _cliente().post("/api/salesforce/sync-sellers", json={"success": True})

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "INVALID_REQUEST"


# ------------------------------------------------------------
# POST /api/salesforce/sync-payment-terms
# ------------------------------------------------------------
REGISTRO_CONDICAO_PAGAMENTO_SALESFORCE = {
    "Name": "001 - 28 dias",
    "BRV_Conta__r": {"BRV_CNPJ__c": "31838128002287"},
}


def test_sync_payment_terms_grava_no_banco(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-payment-terms",
        json={"success": True, "records": [REGISTRO_CONDICAO_PAGAMENTO_SALESFORCE]},
    )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["totalRegistrosSalesforce"] == 1
    assert corpo["totalLinhasGravadas"] == 1

    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias"]


def test_sync_payment_terms_repassa_erro_da_extensao(db_temporario):
    resposta = _cliente().post(
        "/api/salesforce/sync-payment-terms",
        json={"success": False, "error": {"code": "SALESFORCE_TAB_NOT_FOUND", "message": "..."}},
    )

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "SALESFORCE_TAB_NOT_FOUND"


def test_sync_payment_terms_rejeita_corpo_sem_records(db_temporario):
    resposta = _cliente().post("/api/salesforce/sync-payment-terms", json={"success": True})

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "INVALID_REQUEST"


# ------------------------------------------------------------
# POST /api/salesforce/query-vendedores e /query-vendedores/reset
# ------------------------------------------------------------
def test_atualizar_query_vendedores_salva_e_reflete_no_status(query_vendedores_path_temporario):
    resposta = _cliente().post("/api/salesforce/query-vendedores", json={"soql": "SELECT Id FROM Account LIMIT 1"})

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["vendedoresQuery"] == "SELECT Id FROM Account LIMIT 1"

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["vendedoresQuery"] == "SELECT Id FROM Account LIMIT 1"


def test_atualizar_query_vendedores_vazia_rejeitada(query_vendedores_path_temporario):
    resposta = _cliente().post("/api/salesforce/query-vendedores", json={"soql": "   "})

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "INVALID_REQUEST"


def test_restaurar_query_vendedores_volta_ao_padrao(query_vendedores_path_temporario):
    _cliente().post("/api/salesforce/query-vendedores", json={"soql": "SELECT Id FROM Account LIMIT 1"})

    resposta = _cliente().post("/api/salesforce/query-vendedores/reset")

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["vendedoresQuery"] == QUERY_VENDEDORES_SINCRONIZACAO


# ------------------------------------------------------------
# POST /api/salesforce/query-condicoes-pagamento e /reset
# ------------------------------------------------------------
def test_atualizar_query_condicoes_pagamento_salva_e_reflete_no_status(query_condicoes_pagamento_path_temporario):
    resposta = _cliente().post(
        "/api/salesforce/query-condicoes-pagamento", json={"soql": "SELECT Id FROM Account LIMIT 1"}
    )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["condicoesPagamentoQuery"] == "SELECT Id FROM Account LIMIT 1"

    status = _cliente().get("/api/salesforce/status").get_json()
    assert status["condicoesPagamentoQuery"] == "SELECT Id FROM Account LIMIT 1"


def test_atualizar_query_condicoes_pagamento_vazia_rejeitada(query_condicoes_pagamento_path_temporario):
    resposta = _cliente().post("/api/salesforce/query-condicoes-pagamento", json={"soql": "   "})

    assert resposta.status_code == 400
    assert resposta.get_json()["error"]["code"] == "INVALID_REQUEST"


def test_restaurar_query_condicoes_pagamento_volta_ao_padrao(query_condicoes_pagamento_path_temporario):
    _cliente().post("/api/salesforce/query-condicoes-pagamento", json={"soql": "SELECT Id FROM Account LIMIT 1"})

    resposta = _cliente().post("/api/salesforce/query-condicoes-pagamento/reset")

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["success"] is True
    assert corpo["condicoesPagamentoQuery"] == QUERY_CONDICOES_PAGAMENTO_SINCRONIZACAO


# ------------------------------------------------------------
# GET /api/vendedores e /api/condicoes-pagamento
# ------------------------------------------------------------
def test_api_listar_vendedores_retorna_vendedores_do_cliente(db_temporario):
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]
    )

    resposta = _cliente().get("/api/vendedores?cnpj=31838128002287")

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["ok"] is True
    assert corpo["vendedores"] == [{"codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]


def test_api_listar_vendedores_sem_cnpj_rejeitado(db_temporario):
    resposta = _cliente().get("/api/vendedores")

    assert resposta.status_code == 400


def test_api_listar_condicoes_pagamento_retorna_condicoes_do_cliente(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas([{"cnpj": "31838128002287", "plpag": "001 - 28 dias"}])

    resposta = _cliente().get("/api/condicoes-pagamento?cnpj=31838128002287")

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["ok"] is True
    assert corpo["condicoesPagamento"] == ["001 - 28 dias"]


def test_api_listar_condicoes_pagamento_sem_cnpj_rejeitado(db_temporario):
    resposta = _cliente().get("/api/condicoes-pagamento")

    assert resposta.status_code == 400


# ------------------------------------------------------------
# POST /identificar-pedidos
# ------------------------------------------------------------
def test_identificar_pedidos_retorna_cnpj_e_numeros(db_temporario):
    with open("tests/fixtures/pedido_exemplo_1.msg", "rb") as f:
        resposta = _cliente().post(
            "/identificar-pedidos",
            data={"arquivos": (f, "pedido_exemplo_1.msg")},
            content_type="multipart/form-data",
        )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["ok"] is True
    assert corpo["cnpj"] == "31838128002287"
    assert corpo["pedidos"] == [
        {"arquivo": "pedido_exemplo_1.msg", "numeroPedido": "8595308", "cnpj": "31838128002287"}
    ]


def test_identificar_pedidos_permite_lote_com_filiais_da_mesma_raiz(db_temporario):
    # pedido_exemplo_1.msg (CNPJ 31838128002287) e pedido_exemplo_2.msg
    # (CNPJ 31838128000403) são filiais da mesma raiz (31838128) — permitido
    # no mesmo lote (ver DOCUMENTACAO_TECNICA.md, seção 6.1). Só empresas de
    # raízes diferentes são recusadas; esse caso tem teste dedicado em
    # test_web_app.py (test_identificar_pedidos_recusa_empresas_diferentes).
    with open("tests/fixtures/pedido_exemplo_1.msg", "rb") as f1, \
         open("tests/fixtures/pedido_exemplo_2.msg", "rb") as f2:
        resposta = _cliente().post(
            "/identificar-pedidos",
            data={"arquivos": [(f1, "pedido_exemplo_1.msg"), (f2, "pedido_exemplo_2.msg")]},
            content_type="multipart/form-data",
        )

    assert resposta.status_code == 200
    corpo = resposta.get_json()
    assert corpo["ok"] is True
    assert sorted(corpo["cnpjs"]) == ["31838128000403", "31838128002287"]


def test_identificar_pedidos_sem_arquivos_rejeitado(db_temporario):
    resposta = _cliente().post("/identificar-pedidos", data={}, content_type="multipart/form-data")

    assert resposta.status_code == 400
