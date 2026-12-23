import pytest

import app_config


@pytest.fixture()
def permitir_multiplas_empresas_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "config_permitir_multiplas_empresas.txt"
    monkeypatch.setattr(app_config, "PERMITIR_MULTIPLAS_EMPRESAS_PATH", caminho)
    return caminho


def test_permitir_multiplas_empresas_falso_quando_arquivo_nao_existe(permitir_multiplas_empresas_path_temporario):
    assert app_config.permitir_multiplas_empresas_no_lote() is False


def test_definir_permitir_multiplas_empresas_true_grava_arquivo(permitir_multiplas_empresas_path_temporario):
    app_config.definir_permitir_multiplas_empresas_no_lote(True)

    assert permitir_multiplas_empresas_path_temporario.exists()
    assert app_config.permitir_multiplas_empresas_no_lote() is True


def test_definir_permitir_multiplas_empresas_false_grava_arquivo(permitir_multiplas_empresas_path_temporario):
    app_config.definir_permitir_multiplas_empresas_no_lote(True)
    app_config.definir_permitir_multiplas_empresas_no_lote(False)

    assert app_config.permitir_multiplas_empresas_no_lote() is False


def test_permitir_multiplas_empresas_conteudo_invalido_e_falso(permitir_multiplas_empresas_path_temporario):
    permitir_multiplas_empresas_path_temporario.write_text("qualquer coisa", encoding="utf-8")

    assert app_config.permitir_multiplas_empresas_no_lote() is False


@pytest.fixture()
def servidor_correcoes_paths_temporarios(tmp_path, monkeypatch):
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_URL_PATH", tmp_path / "url.txt")
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_TOKEN_PATH", tmp_path / "token.txt")
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_RESPONSAVEL_PATH", tmp_path / "responsavel.txt")


def test_servidor_correcoes_vazio_quando_arquivos_nao_existem(servidor_correcoes_paths_temporarios):
    assert app_config.servidor_correcoes_url() == ""
    assert app_config.servidor_correcoes_token() == ""
    assert app_config.servidor_correcoes_responsavel() == ""
    assert app_config.servidor_correcoes_configurado() is False


def test_definir_configuracao_servidor_correcoes_grava_os_tres_arquivos(servidor_correcoes_paths_temporarios):
    app_config.definir_configuracao_servidor_correcoes("https://exemplo.onrender.com", "token-123", "Adelso")

    assert app_config.servidor_correcoes_url() == "https://exemplo.onrender.com"
    assert app_config.servidor_correcoes_token() == "token-123"
    assert app_config.servidor_correcoes_responsavel() == "Adelso"
    assert app_config.servidor_correcoes_configurado() is True


def test_servidor_correcoes_configurado_falso_quando_falta_token(servidor_correcoes_paths_temporarios):
    app_config.definir_configuracao_servidor_correcoes("https://exemplo.onrender.com", "", "Adelso")

    assert app_config.servidor_correcoes_configurado() is False


@pytest.fixture()
def servidor_correcoes_senha_hash_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "senha_hash.txt"
    monkeypatch.setattr(app_config, "SERVIDOR_CORRECOES_SENHA_HASH_PATH", caminho)
    return caminho


def test_servidor_correcoes_destravado_quando_arquivo_nao_existe(servidor_correcoes_senha_hash_path_temporario):
    assert app_config.servidor_correcoes_travado() is False
    assert app_config.verificar_senha_servidor_correcoes("qualquer") is False


def test_definir_senha_servidor_correcoes_rejeita_vazia(servidor_correcoes_senha_hash_path_temporario):
    with pytest.raises(ValueError):
        app_config.definir_senha_servidor_correcoes("")
    assert app_config.servidor_correcoes_travado() is False


def test_definir_senha_servidor_correcoes_trava_e_verifica(servidor_correcoes_senha_hash_path_temporario):
    app_config.definir_senha_servidor_correcoes("segredo123")

    assert app_config.servidor_correcoes_travado() is True
    assert app_config.verificar_senha_servidor_correcoes("segredo123") is True
    assert app_config.verificar_senha_servidor_correcoes("errada") is False


def test_definir_senha_servidor_correcoes_nao_grava_em_texto_puro(servidor_correcoes_senha_hash_path_temporario):
    app_config.definir_senha_servidor_correcoes("segredo123")

    conteudo = servidor_correcoes_senha_hash_path_temporario.read_text(encoding="utf-8")
    assert "segredo123" not in conteudo


def test_definir_senha_servidor_correcoes_troca_invalida_senha_antiga(servidor_correcoes_senha_hash_path_temporario):
    app_config.definir_senha_servidor_correcoes("velha")
    app_config.definir_senha_servidor_correcoes("nova")

    assert app_config.verificar_senha_servidor_correcoes("velha") is False
    assert app_config.verificar_senha_servidor_correcoes("nova") is True
