import pytest

from salesforce import config as sf_config


@pytest.fixture()
def extension_id_path_temporario(tmp_path, monkeypatch):
    caminho = tmp_path / "salesforce_extension_id.txt"
    monkeypatch.setattr(sf_config, "EXTENSION_ID_PATH", caminho)
    monkeypatch.setattr(sf_config, "SALESFORCE_EXTENSION_ID", "")
    return caminho


def test_obter_extension_id_vazio_quando_arquivo_nao_existe(extension_id_path_temporario):
    assert sf_config.obter_extension_id() == ""


def test_obter_extension_id_usa_constante_quando_arquivo_nao_existe(extension_id_path_temporario, monkeypatch):
    monkeypatch.setattr(sf_config, "SALESFORCE_EXTENSION_ID", "idfixonocodigoaaaaaaaaaaaaaaaaaa")

    assert sf_config.obter_extension_id() == "idfixonocodigoaaaaaaaaaaaaaaaaaa"


def test_salvar_extension_id_grava_arquivo(extension_id_path_temporario):
    resultado = sf_config.salvar_extension_id("ifmnoljhkglifdfknddggeccmpbfahho")

    assert resultado == "ifmnoljhkglifdfknddggeccmpbfahho"
    assert extension_id_path_temporario.exists()
    assert sf_config.obter_extension_id() == "ifmnoljhkglifdfknddggeccmpbfahho"


def test_salvar_extension_id_remove_espacos(extension_id_path_temporario):
    sf_config.salvar_extension_id("  abcdefghijklmnopabcdefghijklmnop  ")

    assert sf_config.obter_extension_id() == "abcdefghijklmnopabcdefghijklmnop"


def test_salvar_extension_id_vazio_levanta_erro(extension_id_path_temporario):
    with pytest.raises(ValueError):
        sf_config.salvar_extension_id("")

    with pytest.raises(ValueError):
        sf_config.salvar_extension_id("   ")

    with pytest.raises(ValueError):
        sf_config.salvar_extension_id(None)


def test_arquivo_tem_prioridade_sobre_constante(extension_id_path_temporario, monkeypatch):
    monkeypatch.setattr(sf_config, "SALESFORCE_EXTENSION_ID", "constanteaaaaaaaaaaaaaaaaaaaaaaa")
    sf_config.salvar_extension_id("dosalvo bbbbbbbbbbbbbbbbbbbbbbbb".replace(" ", ""))

    assert sf_config.obter_extension_id() == "dosalvobbbbbbbbbbbbbbbbbbbbbbbb"
