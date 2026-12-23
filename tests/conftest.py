from pathlib import Path

import pytest

import app_config
import produtos_db

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"


@pytest.fixture(autouse=True)
def isolar_configuracoes_gerais(tmp_path, monkeypatch):
    """Isola toda a suíte dos arquivos reais de configurações gerais
    (permitir múltiplas empresas + URL/token/responsável do servidor
    central de correções) — sem isso, testes que assumem o padrão (ex.:
    bloqueado, ou servidor central não configurado) ficam dependentes do
    estado real do app em disco (ex.: alguém configurou isso testando
    manualmente o app real). Autouse: nenhum teste precisa pedir isso
    explicitamente, e nenhum escreve nos arquivos de verdade.
    """
    monkeypatch.setattr(app_config, "PERMITIR_MULTIPLAS_EMPRESAS_PATH", tmp_path / "config_isolado.txt")
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_URL_PATH", tmp_path / "config_servidor_correcoes_url_isolado.txt")
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_TOKEN_PATH", tmp_path / "config_servidor_correcoes_token_isolado.txt")
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_RESPONSAVEL_PATH", tmp_path / "config_servidor_correcoes_responsavel_isolado.txt")
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_SENHA_HASH_PATH", tmp_path / "config_servidor_correcoes_senha_hash_isolado.txt")


@pytest.fixture()
def db_temporario(tmp_path, monkeypatch):
    caminho_db = tmp_path / "produtos_teste.db"
    monkeypatch.setattr(produtos_db, "DB_PATH", caminho_db)
    produtos_db.inicializar_db()
    return caminho_db


@pytest.fixture()
def db_com_dados(db_temporario):
    xlsx = (FIXTURES_DIR / "produtos_amostra.xlsx").read_bytes()
    clientes_xlsx = (FIXTURES_DIR / "clientes_amostra.xlsx").read_bytes()
    produtos_db.importar_produtos(xlsx)
    produtos_db.importar_clientes(clientes_xlsx)
    return db_temporario
