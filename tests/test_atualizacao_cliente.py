import json

import pytest

import atualizacao_cliente as cliente


class _RespostaFalsa:
    def __init__(self, corpo: dict):
        self._corpo = json.dumps(corpo).encode("utf-8")

    def read(self):
        return self._corpo

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


def test_obter_versao_mais_recente(monkeypatch):
    monkeypatch.setattr(
        cliente.urllib.request, "urlopen",
        lambda req, timeout=None: _RespostaFalsa({"ok": True, "versao": "1.16.0"}),
    )
    assert cliente.obter_versao_mais_recente() == "1.16.0"


def test_obter_versao_mais_recente_nenhuma_publicada(monkeypatch):
    monkeypatch.setattr(
        cliente.urllib.request, "urlopen",
        lambda req, timeout=None: _RespostaFalsa({"ok": True, "versao": None}),
    )
    assert cliente.obter_versao_mais_recente() is None


def test_obter_versao_mais_recente_servidor_devolve_erro(monkeypatch):
    monkeypatch.setattr(
        cliente.urllib.request, "urlopen",
        lambda req, timeout=None: _RespostaFalsa({"ok": False, "mensagem": "Fora do ar."}),
    )
    with pytest.raises(ValueError, match="Fora do ar."):
        cliente.obter_versao_mais_recente()


def test_obter_versao_mais_recente_falha_de_rede(monkeypatch):
    import urllib.error

    def _levanta(req, timeout=None):
        raise urllib.error.URLError("sem conexão")

    monkeypatch.setattr(cliente.urllib.request, "urlopen", _levanta)

    with pytest.raises(ValueError, match="Não foi possível checar"):
        cliente.obter_versao_mais_recente()


def test_url_download_usa_a_url_fixa_do_servidor():
    import app_config
    assert cliente.url_download() == f"{app_config.SERVIDOR_ATUALIZACOES_URL}/api/baixar-atualizacao"


@pytest.mark.parametrize(
    "remota,atual,esperado",
    [
        ("1.16.0", "1.15.1", True),
        ("1.15.1", "1.15.1", False),
        ("1.15.0", "1.15.1", False),
        ("1.9.0", "1.10.0", False),   # comparação numérica, não textual
        ("1.10.0", "1.9.0", True),
        ("2.0.0", "1.15.1", True),
        (None, "1.15.1", False),
        ("", "1.15.1", False),
    ],
)
def test_versao_mais_nova(remota, atual, esperado):
    assert cliente.versao_mais_nova(remota, atual) is esperado
