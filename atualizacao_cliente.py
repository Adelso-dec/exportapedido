"""Checagem de atualização do app desktop contra o servidor central (ver
servidor_correcoes/, rotas /api/versao-mais-recente e
/api/baixar-atualizacao — públicas em leitura, sem token: diferente do
"Servidor de correções central", essa checagem não é opcional nem
configurável pelo usuário, é a mesma URL fixa em toda instalação (ver
app_config.SERVIDOR_ATUALIZACOES_URL).

Só biblioteca padrão (urllib), mesmo motivo de servidor_correcoes_cliente.py:
é uma chamada HTTP simples, não justifica uma dependência nova no app
desktop empacotado.
"""

import json
import urllib.error
import urllib.request

import app_config


def obter_versao_mais_recente() -> str | None:
    """Versão mais recente publicada no servidor central, ou None se
    nunca foi publicada nenhuma. Levanta ValueError em qualquer falha de
    rede/servidor — quem chama (ver web_app.py) trata isso como "não foi
    possível checar agora", nunca como erro fatal.
    """
    url = f"{app_config.SERVIDOR_ATUALIZACOES_URL}/api/versao-mais-recente"
    requisicao = urllib.request.Request(url, method="GET")

    try:
        with urllib.request.urlopen(requisicao, timeout=10) as resposta:
            dados = json.loads(resposta.read().decode("utf-8"))
    except (urllib.error.URLError, TimeoutError, ValueError) as erro:
        raise ValueError(f"Não foi possível checar atualizações: {erro}") from erro

    if not dados.get("ok"):
        raise ValueError(dados.get("mensagem") or "Falha ao checar atualizações.")

    return dados.get("versao")


def url_download() -> str:
    """Link direto (sem token) pra baixar a versão mais recente — o
    servidor central busca o asset no Release privado do GitHub por
    conta própria (ver servidor_correcoes/app.py)."""
    return f"{app_config.SERVIDOR_ATUALIZACOES_URL}/api/baixar-atualizacao"


def _numero_versao(texto: str) -> tuple[int, ...]:
    """"1.16.0" -> (1, 16, 0) — pra comparar versões numericamente, não
    como texto (onde "1.9.0" pareceria "maior" que "1.10.0").
    """
    partes = []
    for pedaco in (texto or "").split("."):
        try:
            partes.append(int(pedaco))
        except ValueError:
            partes.append(0)
    return tuple(partes)


def versao_mais_nova(remota: str | None, atual: str) -> bool:
    """True quando `remota` é uma versão maior que `atual`. None/vazia
    nunca é considerada mais nova."""
    if not remota:
        return False
    return _numero_versao(remota) > _numero_versao(atual)
