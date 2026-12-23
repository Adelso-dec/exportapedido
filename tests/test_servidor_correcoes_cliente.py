import json
import urllib.error

import pytest

import app_config
import servidor_correcoes_cliente as cliente


@pytest.fixture(autouse=True)
def servidor_configurado(monkeypatch):
    monkeypatch.setattr(app_config, "servidor_correcoes_url", lambda: "https://exemplo.onrender.com")
    monkeypatch.setattr(app_config, "servidor_correcoes_token", lambda: "token-123")
    monkeypatch.setattr(app_config, "servidor_correcoes_responsavel", lambda: "Adelso")


class _RespostaFalsa:
    def __init__(self, corpo: dict):
        self._corpo = json.dumps(corpo).encode("utf-8")

    def read(self):
        return self._corpo

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


def test_chamar_sem_url_ou_token_levanta_erro_amigavel(monkeypatch):
    monkeypatch.setattr(app_config, "servidor_correcoes_url", lambda: "")

    with pytest.raises(ValueError, match="não configurado"):
        cliente.listar_correcoes_embalagem_remoto()


def test_listar_correcoes_embalagem_remoto(monkeypatch):
    monkeypatch.setattr(
        cliente.urllib.request, "urlopen",
        lambda req, timeout=None: _RespostaFalsa({"ok": True, "linhas": [{"id_externo": "0502-ME0001"}]}),
    )

    linhas = cliente.listar_correcoes_embalagem_remoto()

    assert linhas == [{"id_externo": "0502-ME0001"}]


def test_salvar_correcao_embalagem_remoto_envia_responsavel(monkeypatch):
    capturado = {}

    def _urlopen_falso(requisicao, timeout=None):
        capturado["corpo"] = json.loads(requisicao.data.decode("utf-8"))
        capturado["headers"] = requisicao.headers
        capturado["url"] = requisicao.full_url
        return _RespostaFalsa({"ok": True})

    monkeypatch.setattr(cliente.urllib.request, "urlopen", _urlopen_falso)

    cliente.salvar_correcao_embalagem_remoto("0502-ME0001", "DZ", 12)

    assert capturado["corpo"] == {
        "id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12, "atualizado_por": "Adelso",
    }
    assert capturado["headers"]["Authorization"] == "Bearer token-123"
    assert capturado["url"] == "https://exemplo.onrender.com/api/correcoes-embalagem"


def test_salvar_correcao_embalagem_remoto_falha_quando_servidor_devolve_ok_false(monkeypatch):
    monkeypatch.setattr(
        cliente.urllib.request, "urlopen",
        lambda req, timeout=None: _RespostaFalsa({"ok": False, "mensagem": "Fator inválido."}),
    )

    with pytest.raises(ValueError, match="Fator inválido."):
        cliente.salvar_correcao_embalagem_remoto("0502-ME0001", "DZ", -1)


def test_chamar_http_error_extrai_mensagem_do_corpo(monkeypatch):
    def _levanta_http_error(requisicao, timeout=None):
        raise urllib.error.HTTPError(
            requisicao.full_url, 401, "Unauthorized", {}, _ErroComCorpo({"mensagem": "Token inválido."}),
        )

    monkeypatch.setattr(cliente.urllib.request, "urlopen", _levanta_http_error)

    with pytest.raises(ValueError, match="Token inválido."):
        cliente.listar_correcoes_embalagem_remoto()


def test_chamar_url_error_mensagem_amigavel(monkeypatch):
    def _levanta_url_error(requisicao, timeout=None):
        raise urllib.error.URLError("conexão recusada")

    monkeypatch.setattr(cliente.urllib.request, "urlopen", _levanta_url_error)

    with pytest.raises(ValueError, match="Não foi possível conectar"):
        cliente.listar_correcoes_embalagem_remoto()


class _ErroComCorpo:
    def __init__(self, corpo: dict):
        self._corpo = json.dumps(corpo).encode("utf-8")

    def read(self):
        return self._corpo

    def close(self):
        pass


def test_remover_correcao_embalagem_remoto(monkeypatch):
    capturado = {}

    def _urlopen_falso(requisicao, timeout=None):
        capturado["corpo"] = json.loads(requisicao.data.decode("utf-8"))
        capturado["url"] = requisicao.full_url
        return _RespostaFalsa({"ok": True})

    monkeypatch.setattr(cliente.urllib.request, "urlopen", _urlopen_falso)

    cliente.remover_correcao_embalagem_remoto("0502-ME0001", "DZ")

    assert capturado["corpo"] == {"id_externo": "0502-ME0001", "tipo_embalagem": "DZ"}
    assert capturado["url"] == "https://exemplo.onrender.com/api/correcoes-embalagem/remover"


def test_listar_de_para_cliente_remoto(monkeypatch):
    monkeypatch.setattr(
        cliente.urllib.request, "urlopen",
        lambda req, timeout=None: _RespostaFalsa({"ok": True, "linhas": [{"codigo_cliente": "45522"}]}),
    )

    assert cliente.listar_de_para_cliente_remoto() == [{"codigo_cliente": "45522"}]


def test_salvar_de_para_cliente_remoto(monkeypatch):
    capturado = {}

    def _urlopen_falso(requisicao, timeout=None):
        capturado["corpo"] = json.loads(requisicao.data.decode("utf-8"))
        return _RespostaFalsa({"ok": True})

    monkeypatch.setattr(cliente.urllib.request, "urlopen", _urlopen_falso)

    cliente.salvar_de_para_cliente_remoto("11222333000181", "45522", "0502-ME0001")

    assert capturado["corpo"] == {
        "cnpj_cliente": "11222333000181", "codigo_cliente": "45522", "id_externo": "0502-ME0001",
        "atualizado_por": "Adelso",
    }


def test_remover_de_para_cliente_remoto(monkeypatch):
    capturado = {}

    def _urlopen_falso(requisicao, timeout=None):
        capturado["corpo"] = json.loads(requisicao.data.decode("utf-8"))
        return _RespostaFalsa({"ok": True})

    monkeypatch.setattr(cliente.urllib.request, "urlopen", _urlopen_falso)

    cliente.remover_de_para_cliente_remoto("11222333000181", "45522")

    assert capturado["corpo"] == {"cnpj_cliente": "11222333000181", "codigo_cliente": "45522"}
