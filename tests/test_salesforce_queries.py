import pytest

from salesforce import queries as sf_queries


@pytest.fixture()
def query_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "query_produtos_sincronizacao.txt"
    monkeypatch.setattr(sf_queries, "QUERY_PRODUTOS_PATH", caminho)
    return caminho


def test_obter_query_produtos_retorna_padrao_quando_arquivo_nao_existe(query_path_temporario):
    assert sf_queries.obter_query_produtos() == sf_queries.QUERY_PRODUTOS_SINCRONIZACAO


def test_salvar_query_produtos_grava_arquivo(query_path_temporario):
    sf_queries.salvar_query_produtos("SELECT Id FROM Product2 LIMIT 1")

    assert query_path_temporario.exists()
    assert sf_queries.obter_query_produtos() == "SELECT Id FROM Product2 LIMIT 1"


def test_salvar_query_produtos_remove_espacos_nas_bordas(query_path_temporario):
    sf_queries.salvar_query_produtos("   SELECT Id FROM Product2   \n\n")

    assert sf_queries.obter_query_produtos() == "SELECT Id FROM Product2"


def test_salvar_query_produtos_vazia_levanta_erro(query_path_temporario):
    with pytest.raises(ValueError):
        sf_queries.salvar_query_produtos("")

    with pytest.raises(ValueError):
        sf_queries.salvar_query_produtos("   ")

    with pytest.raises(ValueError):
        sf_queries.salvar_query_produtos(None)


def test_restaurar_query_padrao_remove_arquivo_e_retorna_padrao(query_path_temporario):
    sf_queries.salvar_query_produtos("SELECT Id FROM Product2 LIMIT 1")

    resultado = sf_queries.restaurar_query_padrao()

    assert resultado == sf_queries.QUERY_PRODUTOS_SINCRONIZACAO
    assert not query_path_temporario.exists()
    assert sf_queries.obter_query_produtos() == sf_queries.QUERY_PRODUTOS_SINCRONIZACAO


def test_restaurar_query_padrao_sem_arquivo_nao_levanta(query_path_temporario):
    resultado = sf_queries.restaurar_query_padrao()

    assert resultado == sf_queries.QUERY_PRODUTOS_SINCRONIZACAO


# ------------------------------------------------------------
# Consulta de clientes (mesmo padrão da consulta de produtos acima)
# ------------------------------------------------------------
@pytest.fixture()
def query_clientes_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "query_clientes_sincronizacao.txt"
    monkeypatch.setattr(sf_queries, "QUERY_CLIENTES_PATH", caminho)
    return caminho


def test_obter_query_clientes_retorna_padrao_quando_arquivo_nao_existe(query_clientes_path_temporario):
    assert sf_queries.obter_query_clientes() == sf_queries.QUERY_CLIENTES_SINCRONIZACAO


def test_salvar_query_clientes_grava_arquivo(query_clientes_path_temporario):
    sf_queries.salvar_query_clientes("SELECT Id FROM Account LIMIT 1")

    assert query_clientes_path_temporario.exists()
    assert sf_queries.obter_query_clientes() == "SELECT Id FROM Account LIMIT 1"


def test_salvar_query_clientes_remove_espacos_nas_bordas(query_clientes_path_temporario):
    sf_queries.salvar_query_clientes("   SELECT Id FROM Account   \n\n")

    assert sf_queries.obter_query_clientes() == "SELECT Id FROM Account"


def test_salvar_query_clientes_vazia_levanta_erro(query_clientes_path_temporario):
    with pytest.raises(ValueError):
        sf_queries.salvar_query_clientes("")

    with pytest.raises(ValueError):
        sf_queries.salvar_query_clientes("   ")

    with pytest.raises(ValueError):
        sf_queries.salvar_query_clientes(None)


def test_restaurar_query_clientes_padrao_remove_arquivo_e_retorna_padrao(query_clientes_path_temporario):
    sf_queries.salvar_query_clientes("SELECT Id FROM Account LIMIT 1")

    resultado = sf_queries.restaurar_query_clientes_padrao()

    assert resultado == sf_queries.QUERY_CLIENTES_SINCRONIZACAO
    assert not query_clientes_path_temporario.exists()
    assert sf_queries.obter_query_clientes() == sf_queries.QUERY_CLIENTES_SINCRONIZACAO


def test_restaurar_query_clientes_padrao_sem_arquivo_nao_levanta(query_clientes_path_temporario):
    resultado = sf_queries.restaurar_query_clientes_padrao()

    assert resultado == sf_queries.QUERY_CLIENTES_SINCRONIZACAO


def test_query_produtos_e_clientes_sao_independentes(query_path_temporario, query_clientes_path_temporario):
    sf_queries.salvar_query_produtos("SELECT Id FROM Product2")
    sf_queries.salvar_query_clientes("SELECT Id FROM Account")

    assert sf_queries.obter_query_produtos() == "SELECT Id FROM Product2"
    assert sf_queries.obter_query_clientes() == "SELECT Id FROM Account"
