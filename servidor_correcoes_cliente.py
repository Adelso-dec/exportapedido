"""Cliente HTTP do servidor central de correções (embalagem + de/para de
código do cliente) — ver pasta servidor_correcoes/ (repositório
separado, hospedado no Render, com banco Postgres no Neon). Só biblioteca
padrão (urllib): são 6 chamadas simples de GET/POST com JSON, não
justifica uma dependência nova (requests) no app desktop.

Todas as funções levantam ValueError com mensagem amigável em qualquer
falha (sem token/URL configurado, servidor fora do ar, erro de
validação devolvido pelo servidor) — quem chama (web_app.py) já sabe
tratar ValueError e devolver como erro pra tela, igual o resto do app.
"""

import json
import urllib.error
import urllib.request

import app_config


def _chamar(metodo: str, caminho: str, corpo: dict | None = None) -> dict:
    url = app_config.servidor_correcoes_url()
    token = app_config.servidor_correcoes_token()
    if not url or not token:
        raise ValueError(
            "Servidor de correções não configurado — vá em Configurações e preencha "
            "a URL e o token do servidor central."
        )

    requisicao = urllib.request.Request(
        url.rstrip("/") + caminho,
        method=metodo,
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        data=json.dumps(corpo).encode("utf-8") if corpo is not None else None,
    )

    try:
        with urllib.request.urlopen(requisicao, timeout=15) as resposta:
            return json.loads(resposta.read().decode("utf-8"))
    except urllib.error.HTTPError as erro:
        mensagem = f"Erro {erro.code} no servidor de correções."
        try:
            mensagem = json.loads(erro.read().decode("utf-8")).get("mensagem") or mensagem
        except Exception:
            pass
        raise ValueError(mensagem) from erro
    except urllib.error.URLError as erro:
        raise ValueError(f"Não foi possível conectar ao servidor de correções: {erro.reason}") from erro


def _exigir_ok(resultado: dict, mensagem_padrao: str) -> None:
    if not resultado.get("ok"):
        raise ValueError(resultado.get("mensagem") or mensagem_padrao)


# ------------------------------------------------------------
# correções de embalagem
# ------------------------------------------------------------
def listar_correcoes_embalagem_remoto() -> list[dict]:
    return _chamar("GET", "/api/correcoes-embalagem")["linhas"]


def salvar_correcao_embalagem_remoto(id_externo: str, tipo_embalagem: str, fator_conversao) -> None:
    resultado = _chamar(
        "POST",
        "/api/correcoes-embalagem",
        {
            "id_externo": id_externo,
            "tipo_embalagem": tipo_embalagem,
            "fator_conversao": fator_conversao,
            "atualizado_por": app_config.servidor_correcoes_responsavel(),
        },
    )
    _exigir_ok(resultado, "Falha ao salvar a correção no servidor central.")


def remover_correcao_embalagem_remoto(id_externo: str, tipo_embalagem: str) -> None:
    resultado = _chamar(
        "POST",
        "/api/correcoes-embalagem/remover",
        {"id_externo": id_externo, "tipo_embalagem": tipo_embalagem},
    )
    _exigir_ok(resultado, "Falha ao remover a correção no servidor central.")


# ------------------------------------------------------------
# de/para de código do cliente
# ------------------------------------------------------------
def listar_de_para_cliente_remoto() -> list[dict]:
    return _chamar("GET", "/api/de-para-cliente")["linhas"]


def salvar_de_para_cliente_remoto(cnpj_cliente: str, codigo_cliente: str, id_externo: str) -> None:
    resultado = _chamar(
        "POST",
        "/api/de-para-cliente",
        {
            "cnpj_cliente": cnpj_cliente,
            "codigo_cliente": codigo_cliente,
            "id_externo": id_externo,
            "atualizado_por": app_config.servidor_correcoes_responsavel(),
        },
    )
    _exigir_ok(resultado, "Falha ao salvar o de/para no servidor central.")


def remover_de_para_cliente_remoto(cnpj_cliente: str, codigo_cliente: str) -> None:
    resultado = _chamar(
        "POST",
        "/api/de-para-cliente/remover",
        {"cnpj_cliente": cnpj_cliente, "codigo_cliente": codigo_cliente},
    )
    _exigir_ok(resultado, "Falha ao remover o de/para no servidor central.")
