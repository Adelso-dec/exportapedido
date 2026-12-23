from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import datetime
from io import BytesIO
import json
import multiprocessing
import os
import sys
import threading
import time
import uuid
import zipfile

from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import Workbook

import app_config
import app_paths
import atualizacao_cliente
from logging_config import setup_logging
from pedido_parser import (
    _ajustar_largura_colunas_pelo_cabecalho,
    avaliar_falta,
    calcular_linhas_critica,
    criar_planilha_faltas,
    criar_planilha_pedido,
    escolher_embalagem_exportacao,
    gerar_nome_arquivo_critica,
    gerar_nome_arquivo_pedido,
    parsear_arquivo_pedido,
)
import produtos_db
import servidor_correcoes_cliente
from relatorios_pdf import gerar_pdf_relatorio
from salesforce import config as salesforce_config
from salesforce.queries import (
    QUERY_TESTE_PRODUTOS,
    obter_query_clientes,
    obter_query_condicoes_pagamento,
    obter_query_produtos,
    obter_query_vendedores,
    restaurar_query_clientes_padrao,
    restaurar_query_condicoes_pagamento_padrao,
    restaurar_query_padrao,
    restaurar_query_vendedores_padrao,
    salvar_query_clientes,
    salvar_query_condicoes_pagamento,
    salvar_query_produtos,
    salvar_query_vendedores,
)
from salesforce.sync import (
    transformar_clientes,
    transformar_condicoes_pagamento,
    transformar_embalagens_produtos,
    transformar_produtos,
    transformar_vendedores,
)

app = Flask(__name__)
logger = setup_logging("exporta_pedido.web")

# Atualizado manualmente a cada release — mesmo número usado no nome do
# executável/pasta gerados pelo PyInstaller (ExportaPedido_v{VERSAO_APP}),
# exibido no rodapé das páginas pra identificar qual build está rodando.
VERSAO_APP = "1.15.1"

UPLOAD_DIR = app_paths.DADOS_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)

# ------------------------------------------------------------
# Checagem de atualização disponível (ver atualizacao_cliente.py) — feita
# uma única vez, em segundo plano, perto do início da execução (ver fim
# deste arquivo) e guardada aqui. GET /api/atualizacao-disponivel só lê
# este dicionário, nunca bate na rede de novo — evita qualquer delay
# perceptível numa tela que carrega o tempo todo (_header.html). Falha
# de rede/servidor fora do ar vira "nenhuma atualização conhecida", nunca
# um erro visível pro usuário.
_ESTADO_ATUALIZACAO = {"versao_mais_recente": None}


def _checar_atualizacao_em_segundo_plano() -> None:
    try:
        _ESTADO_ATUALIZACAO["versao_mais_recente"] = atualizacao_cliente.obter_versao_mais_recente()
    except ValueError as e:
        logger.info("Checagem de atualização não disponível agora: %s", e)

# ------------------------------------------------------------
# Jobs de processamento em background (ver seção "/processar" para o
# porquê: permitem reportar progresso real "x/total" ao navegador
# enquanto um lote grande de .eml/.msg é processado).
# ------------------------------------------------------------
_JOBS: dict[str, dict] = {}
_JOBS_LOCK = threading.Lock()
_JOB_TTL_SEGUNDOS = 60 * 60


def _limpar_jobs_antigos() -> None:
    """Remove jobs concluídos há mais de _JOB_TTL_SEGUNDOS — evita acumular
    na memória resultados que o navegador nunca veio buscar (ex.: aba
    fechada antes do fim do processamento)."""
    agora = time.time()
    expirados = [
        job_id
        for job_id, job in _JOBS.items()
        if job["concluido"] and (agora - job["criado_em"]) > _JOB_TTL_SEGUNDOS
    ]
    for job_id in expirados:
        del _JOBS[job_id]


@app.route("/")
def index():
    return render_template(
        "index.html", info_cadastro=produtos_db.info_cadastro_produtos(), versao=VERSAO_APP
    )


@app.get("/api/cadastro-status")
def cadastro_status():
    """Consulta leve (sem re-renderizar a página) se o cadastro de produtos
    está desatualizado — usada pelo polling em _header.html pra recarregar
    a tela de "Exportar pedidos" sozinha assim que o cadastro ficar fresco
    de novo, sem depender do estado da extensão do Salesforce."""
    return {"desatualizado": produtos_db.info_cadastro_produtos()["desatualizado"]}


@app.get("/api/atualizacao-disponivel")
def api_atualizacao_disponivel():
    """Lida pelo _header.html em toda página — nunca bate na rede aqui
    (ver _checar_atualizacao_em_segundo_plano/_ESTADO_ATUALIZACAO), só lê
    o resultado da única checagem feita ao iniciar o app.

    `Cache-Control: no-store` explícito: sem isso, o navegador pode
    reaproveitar uma resposta antiga num F5 normal (viu-se na prática —
    aviso de versão "nova" continuando na tela depois do servidor já
    saber que não há atualização nenhuma), já que é um GET sem corpo e
    sem cabeçalho de cache nenhum por padrão.
    """
    versao_mais_recente = _ESTADO_ATUALIZACAO.get("versao_mais_recente")
    disponivel = atualizacao_cliente.versao_mais_nova(versao_mais_recente, VERSAO_APP)
    resposta = jsonify({
        "disponivel": disponivel,
        "versaoAtual": VERSAO_APP,
        "versaoNova": versao_mais_recente if disponivel else None,
        "urlDownload": atualizacao_cliente.url_download() if disponivel else None,
    })
    resposta.headers["Cache-Control"] = "no-store"
    return resposta


@app.get("/config")
def cadastro():
    return render_template("cadastro.html", versao=VERSAO_APP)


@app.get("/atualizacoes")
def atualizacoes():
    return render_template(
        "atualizacoes.html", info_cadastro=produtos_db.info_cadastro_produtos(), versao=VERSAO_APP
    )


@app.get("/api/configuracoes")
def api_obter_configuracoes():
    """Configurações gerais de comportamento (ver app_config.py) — lidas
    pelo JS de /cadastro ao carregar a página.

    Quando o servidor de correções está travado (ver
    app_config.servidor_correcoes_travado), a URL/token/responsável NÃO
    voltam aqui — só depois de um POST
    /api/configuracoes/servidor-correcoes/desbloquear com a senha certa.
    Sem isso, a trava da tela não protegeria nada: qualquer um com acesso
    à aba de rede do navegador veria o token de qualquer forma.
    """
    travado = app_config.servidor_correcoes_travado()
    return {
        "permitirMultiplasEmpresas": app_config.permitir_multiplas_empresas_no_lote(),
        "servidorCorrecoesTravado": travado,
        "servidorCorrecoesUrl": "" if travado else app_config.servidor_correcoes_url(),
        "servidorCorrecoesToken": "" if travado else app_config.servidor_correcoes_token(),
        "servidorCorrecoesResponsavel": "" if travado else app_config.servidor_correcoes_responsavel(),
    }


@app.post("/api/configuracoes/permitir-multiplas-empresas")
def api_definir_permitir_multiplas_empresas():
    """Liga/desliga a opção de aceitar mais de uma empresa (raiz de CNPJ)
    no mesmo lote em /identificar-pedidos — ver app_config.py.
    """
    dados = request.get_json(silent=True) or {}
    valor = bool(dados.get("valor"))
    app_config.definir_permitir_multiplas_empresas_no_lote(valor)
    logger.info("Configuração alterada: permitir múltiplas empresas no mesmo lote = %s", valor)
    return {"ok": True, "permitirMultiplasEmpresas": valor}


@app.post("/api/configuracoes/servidor-correcoes")
def api_definir_servidor_correcoes():
    """Grava URL/token/responsável do servidor central de correções (ver
    app_config.py e servidor_correcoes_cliente.py).

    Na primeira vez (tela ainda não travada), exige `senha` no corpo — essa
    senha passa a travar a tela a partir de agora. Depois de travada,
    exige a senha atual em `senha` pra autorizar a gravação; `nova_senha`
    (opcional) troca a senha nessa mesma chamada.
    """
    dados = request.get_json(silent=True) or {}
    url = str(dados.get("url") or "").strip()
    token = str(dados.get("token") or "").strip()
    responsavel = str(dados.get("responsavel") or "").strip()
    senha = str(dados.get("senha") or "")
    nova_senha = str(dados.get("nova_senha") or "").strip()

    if app_config.servidor_correcoes_travado():
        if not app_config.verificar_senha_servidor_correcoes(senha):
            return {"ok": False, "mensagem": "Senha de segurança incorreta."}, 401
        if nova_senha:
            app_config.definir_senha_servidor_correcoes(nova_senha)
    else:
        try:
            app_config.definir_senha_servidor_correcoes(senha)
        except ValueError as e:
            return {"ok": False, "mensagem": str(e)}, 400

    app_config.definir_configuracao_servidor_correcoes(url, token, responsavel)
    logger.info("Servidor de correções configurado: url=%s, responsavel=%s", url or "(vazio)", responsavel or "(vazio)")
    return {"ok": True}


@app.post("/api/configuracoes/servidor-correcoes/desbloquear")
def api_desbloquear_servidor_correcoes():
    """Confere a senha de segurança e devolve a URL/token/responsável
    salvos, pra tela mostrar e permitir editar — ver GET
    /api/configuracoes (nunca devolve esses valores enquanto travado).
    """
    dados = request.get_json(silent=True) or {}
    senha = str(dados.get("senha") or "")

    if not app_config.servidor_correcoes_travado():
        return {"ok": False, "mensagem": "A configuração não está travada."}, 400

    if not app_config.verificar_senha_servidor_correcoes(senha):
        return {"ok": False, "mensagem": "Senha de segurança incorreta."}, 401

    return {
        "ok": True,
        "url": app_config.servidor_correcoes_url(),
        "token": app_config.servidor_correcoes_token(),
        "responsavel": app_config.servidor_correcoes_responsavel(),
    }


@app.get("/cadastro/embalagens")
def cadastro_embalagens():
    return render_template("embalagens.html", versao=VERSAO_APP)


@app.get("/relatorios")
def relatorios():
    return render_template("relatorios.html", versao=VERSAO_APP)


@app.get("/ajuda")
def ajuda():
    return render_template("ajuda.html", versao=VERSAO_APP)


# Cada entrada: a função de query (produtos_db.relatorio_*), o título pro
# PDF/aba do Excel, o cabeçalho visível e as chaves (na mesma ordem) pra
# extrair cada coluna do dict que a função de query devolve. Um só lugar
# pra registrar um relatório novo — a rota de listar e a de exportar usam
# o mesmo registro, sem duplicar nada por tipo.
RELATORIOS_DISPONIVEIS = {
    "criticas": {
        "funcao": produtos_db.relatorio_criticas,
        "titulo": "Relatório de Crítica",
        "cabecalho": [
            "Número do Pedido", "CNPJ", "Razão Social", "Cód. Acrus", "Código do Produto",
            "EAN", "Descrição", "Quantidade Pedida", "Quantidade Atendida", "Quantidade em Falta",
            "Preço do Pedido", "Valor Total Pedido", "Preço de Tabela", "Valor Total de Tabela", "Crítica",
        ],
        "colunas": [
            "numero_pedido", "cnpj_cliente", "razao_social", "codigo_acrus", "codigo_produto",
            "ean", "descricao", "quantidade_pedida", "quantidade_atendida", "quantidade",
            "preco_pedido", "valor_total_pedido", "preco_tabela", "valor_total_tabela", "motivo_critica",
        ],
    },
    "pedidos": {
        "funcao": produtos_db.relatorio_pedidos,
        "titulo": "Relatório por Pedidos",
        "cabecalho": [
            "Número do Pedido", "CNPJ", "Razão Social", "Vendedor", "Condição de Pagamento",
            "Gerou Pedido", "Gerou Crítica", "Valor Total Pedido", "Valor Total Crítica",
            "Arquivo de Origem", "Processado em",
        ],
        "colunas": [
            "numero_pedido", "cnpj_cliente", "razao_social", "vendedor", "condicao_pagamento",
            "gerou_pedido", "gerou_critica", "valor_total_pedido", "valor_total_critica",
            "arquivo_origem", "processado_em",
        ],
    },
    "clientes": {
        "funcao": produtos_db.relatorio_clientes,
        "titulo": "Relatório por Cliente",
        "cabecalho": [
            "CNPJ", "Razão Social", "Total de Pedidos", "Valor Total Pedido", "Valor Total Crítica",
        ],
        "colunas": ["cnpj_cliente", "razao_social", "total_pedidos", "valor_total_pedido", "valor_total_critica"],
    },
    "produtos": {
        "funcao": produtos_db.relatorio_produtos,
        "titulo": "Relatório por Produtos",
        "cabecalho": [
            "Código do Produto", "Cód. Acrus", "Descrição", "Quantidade Total", "Valor Total",
            "Vezes Criticado", "Total de Linhas",
        ],
        "colunas": [
            "codigo_produto", "codigo_acrus", "descricao", "quantidade_total", "valor_total",
            "vezes_criticado", "total_linhas",
        ],
    },
    "motivos-critica": {
        "funcao": produtos_db.relatorio_motivos_critica,
        "titulo": "Relatório por Motivos de Crítica",
        "cabecalho": ["Motivo da Crítica", "Total de Itens", "Valor Total Perdido"],
        "colunas": ["motivo_critica", "total_itens", "valor_total_perdido"],
    },
    "produtos-criticados": {
        "funcao": produtos_db.relatorio_produtos_criticados,
        "titulo": "Produtos Mais Criticados",
        "cabecalho": [
            "Código do Produto", "Cód. Acrus", "Descrição", "Vezes Criticado", "Valor Total Perdido",
        ],
        "colunas": ["codigo_produto", "codigo_acrus", "descricao", "vezes_criticado", "valor_total_perdido"],
    },
    "clientes-taxa-critica": {
        "funcao": produtos_db.relatorio_clientes_taxa_critica,
        "titulo": "Clientes - Taxa de Crítica",
        "cabecalho": [
            "CNPJ", "Razão Social", "Total de Pedidos", "Pedidos com Crítica",
            "Taxa de Crítica (%)", "Valor Total Crítica",
        ],
        "colunas": [
            "cnpj_cliente", "razao_social", "total_pedidos", "pedidos_com_critica",
            "taxa_critica_pct", "valor_total_critica",
        ],
    },
    "vendedores-taxa-critica": {
        "funcao": produtos_db.relatorio_vendedores_taxa_critica,
        "titulo": "Vendedores - Taxa de Crítica",
        "cabecalho": [
            "Vendedor", "Total de Pedidos", "Pedidos com Crítica", "Taxa de Crítica (%)", "Valor Total Crítica",
        ],
        "colunas": ["vendedor", "total_pedidos", "pedidos_com_critica", "taxa_critica_pct", "valor_total_critica"],
    },
}


def _filtros_relatorio_da_querystring() -> dict:
    return {
        "data_inicio": request.args.get("data_inicio") or None,
        "data_fim": request.args.get("data_fim") or None,
        "numero_pedido": request.args.get("numero_pedido") or None,
        "cnpj": request.args.get("cnpj") or None,
        "cnpj_raiz": request.args.get("cnpj_raiz") or None,
        "produto": request.args.get("produto") or None,
    }


@app.get("/api/relatorios/<tipo>")
def api_relatorio(tipo):
    config_relatorio = RELATORIOS_DISPONIVEIS.get(tipo)
    if config_relatorio is None:
        return {"ok": False, "mensagem": f"Relatório desconhecido: {tipo}"}, 404

    linhas = config_relatorio["funcao"](_filtros_relatorio_da_querystring())
    return {
        "ok": True,
        "cabecalho": config_relatorio["cabecalho"],
        "colunas": config_relatorio["colunas"],
        "linhas": linhas,
    }


def _formatar_valor_exportacao(coluna: str, valor):
    """"processado_em" vem do banco em ISO 8601 completo (microssegundos +
    fuso, ex. "2026-12-03T13:58:33.665182-03:00") — bem mais longo do que
    precisa pra leitura humana numa planilha/PDF, e um dos motivos de as
    colunas ficarem apertadas no PDF. Reduzido pra "DD/MM/AAAA HH:MM" só
    na exportação; a API JSON (/api/relatorios/<tipo>) continua devolvendo
    o valor cru, caso algo mais precise da precisão completa.
    """
    if coluna == "processado_em" and isinstance(valor, str) and valor:
        try:
            return datetime.fromisoformat(valor).strftime("%d/%m/%Y %H:%M")
        except ValueError:
            return valor
    return valor


def _gerar_xlsx_relatorio(titulo: str, cabecalho: list[str], linhas: list[list]) -> BytesIO:
    wb = Workbook()
    ws = wb.active
    ws.title = titulo[:31]  # limite do Excel para nome de aba
    ws.append(cabecalho)
    _ajustar_largura_colunas_pelo_cabecalho(ws, cabecalho)
    for linha in linhas:
        ws.append(linha)
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


@app.get("/api/relatorios/<tipo>/exportar/<formato>")
def api_relatorio_exportar(tipo, formato):
    config_relatorio = RELATORIOS_DISPONIVEIS.get(tipo)
    if config_relatorio is None:
        return f"Relatório desconhecido: {tipo}", 404
    if formato not in ("xlsx", "pdf"):
        return f"Formato não suportado: {formato}", 400

    linhas = config_relatorio["funcao"](_filtros_relatorio_da_querystring())
    linhas_tabela = [
        [_formatar_valor_exportacao(coluna, linha.get(coluna)) for coluna in config_relatorio["colunas"]]
        for linha in linhas
    ]

    if formato == "xlsx":
        buffer = _gerar_xlsx_relatorio(config_relatorio["titulo"], config_relatorio["cabecalho"], linhas_tabela)
        mimetype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        buffer = gerar_pdf_relatorio(config_relatorio["titulo"], config_relatorio["cabecalho"], linhas_tabela)
        mimetype = "application/pdf"

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"relatorio_{tipo}.{formato}",
        mimetype=mimetype,
    )


@app.get("/api/embalagens/<busca>")
def api_buscar_embalagens(busca):
    """Dados de um produto para a tela de correção de embalagens — aceita
    Ref ou EAN (ver produtos_db.buscar_produto_embalagens).
    """
    return produtos_db.buscar_produto_embalagens(busca)


def _publicar_em_segundo_plano(descricao: str, funcao_remota, *args) -> None:
    """Chama `funcao_remota(*args)` (uma das funções de
    servidor_correcoes_cliente) numa thread solta, sem bloquear quem
    chamou. Usada depois de já ter gravado local — a gravação local nunca
    espera a publicação central, pra não trazer de volta o delay de rede
    (ida e volta até o Render + possível "acordar" o serviço/banco, que
    estão em planos gratuitos) pra dentro do clique de salvar/remover.

    Falha aqui só vira log de aviso: o dado já está correto local: a
    correção/de-para fica valendo nesta máquina; só não propaga pras
    outras até uma publicação futura bem-sucedida (nova tentativa de
    salvar/remover) ou, se a central já tiver uma versão mais recente,
    até a próxima "Sincronizar correções" — ver
    produtos_db.importar_correcoes_embalagem_remotas/
    importar_de_para_cliente_remoto (reconciliam com o que está publicado).
    """

    def _tentar():
        try:
            funcao_remota(*args)
        except ValueError as e:
            logger.warning(
                "Falha ao publicar no servidor central (%s): %s — ficou só local por enquanto.",
                descricao, e,
            )

    threading.Thread(target=_tentar, daemon=True).start()


@app.post("/api/embalagens/correcao")
def api_salvar_correcao_embalagem():
    """Grava/atualiza a correção manual de uma embalagem (ver
    produtos_db.salvar_correcao_embalagem) — usada quando o fator de
    conversão sincronizado do Salesforce está errado.
    """
    dados = request.get_json(silent=True) or {}
    id_externo = str(dados.get("id_externo") or "").strip()
    tipo_embalagem = str(dados.get("tipo_embalagem") or "").strip()
    fator_conversao = dados.get("fator_conversao")

    try:
        produtos_db.salvar_correcao_embalagem(id_externo, tipo_embalagem, fator_conversao)
    except ValueError as e:
        return {"ok": False, "mensagem": str(e)}, 400

    logger.info(
        "Correção manual de embalagem gravada: %s %s -> fator %s",
        id_externo, tipo_embalagem.upper(), fator_conversao,
    )

    if app_config.servidor_correcoes_configurado():
        _publicar_em_segundo_plano(
            f"correção de embalagem {id_externo} {tipo_embalagem.upper()}",
            servidor_correcoes_cliente.salvar_correcao_embalagem_remoto,
            id_externo, tipo_embalagem, fator_conversao,
        )

    return {"ok": True, "produto": produtos_db.buscar_produto_embalagens(id_externo)}


@app.post("/api/embalagens/correcao/remover")
def api_remover_correcao_embalagem():
    """Remove a correção manual de uma embalagem, revertendo ao valor
    sincronizado do Salesforce (ver produtos_db.remover_correcao_embalagem).
    """
    dados = request.get_json(silent=True) or {}
    id_externo = str(dados.get("id_externo") or "").strip()
    tipo_embalagem = str(dados.get("tipo_embalagem") or "").strip()

    if not id_externo or not tipo_embalagem:
        return {"ok": False, "mensagem": "Informe o produto e o tipo de embalagem."}, 400

    produtos_db.remover_correcao_embalagem(id_externo, tipo_embalagem)
    logger.info("Correção manual de embalagem removida: %s %s", id_externo, tipo_embalagem.upper())

    if app_config.servidor_correcoes_configurado():
        _publicar_em_segundo_plano(
            f"remoção de correção de embalagem {id_externo} {tipo_embalagem.upper()}",
            servidor_correcoes_cliente.remover_correcao_embalagem_remoto,
            id_externo, tipo_embalagem,
        )

    return {"ok": True, "produto": produtos_db.buscar_produto_embalagens(id_externo)}


@app.get("/api/de-para-cliente")
def api_listar_de_para_cliente():
    """Todos os de/paras (código do cliente <-> produto) cadastrados —
    ver produtos_db.listar_de_para_cliente."""
    return {"ok": True, "linhas": produtos_db.listar_de_para_cliente()}


@app.post("/api/de-para-cliente")
def api_salvar_de_para_cliente():
    """Grava/atualiza um de/para entre o código do produto no sistema do
    cliente e a Ref do nosso cadastro (ver produtos_db.salvar_de_para_cliente)
    — usado quando o e-mail/PDF do pedido não traz uma referência
    reconhecível pra esse item.
    """
    dados = request.get_json(silent=True) or {}
    cnpj_cliente = str(dados.get("cnpj_cliente") or "").strip()
    codigo_cliente = str(dados.get("codigo_cliente") or "").strip()
    id_externo = str(dados.get("id_externo") or "").strip()

    try:
        produtos_db.salvar_de_para_cliente(cnpj_cliente, codigo_cliente, id_externo)
    except ValueError as e:
        return {"ok": False, "mensagem": str(e)}, 400

    logger.info(
        "De/para gravado: cliente %s, código %s -> %s", cnpj_cliente, codigo_cliente, id_externo,
    )

    if app_config.servidor_correcoes_configurado():
        _publicar_em_segundo_plano(
            f"de/para cliente {cnpj_cliente} código {codigo_cliente}",
            servidor_correcoes_cliente.salvar_de_para_cliente_remoto,
            cnpj_cliente, codigo_cliente, id_externo,
        )

    return {"ok": True, "linhas": produtos_db.listar_de_para_cliente()}


@app.post("/api/de-para-cliente/remover")
def api_remover_de_para_cliente():
    """Remove um de/para entre código do cliente e produto (ver
    produtos_db.remover_de_para_cliente)."""
    dados = request.get_json(silent=True) or {}
    cnpj_cliente = str(dados.get("cnpj_cliente") or "").strip()
    codigo_cliente = str(dados.get("codigo_cliente") or "").strip()

    if not cnpj_cliente or not codigo_cliente:
        return {"ok": False, "mensagem": "Informe o CNPJ do cliente e o código do produto."}, 400

    produtos_db.remover_de_para_cliente(cnpj_cliente, codigo_cliente)
    logger.info("De/para removido: cliente %s, código %s", cnpj_cliente, codigo_cliente)

    if app_config.servidor_correcoes_configurado():
        _publicar_em_segundo_plano(
            f"remoção de de/para cliente {cnpj_cliente} código {codigo_cliente}",
            servidor_correcoes_cliente.remover_de_para_cliente_remoto,
            cnpj_cliente, codigo_cliente,
        )

    return {"ok": True, "linhas": produtos_db.listar_de_para_cliente()}


@app.post("/api/sincronizar-correcoes-centrais")
def api_sincronizar_correcoes_centrais():
    """Puxa do servidor central (ver servidor_correcoes_cliente.py) as
    correções de embalagem e os de/paras de código do cliente, e grava
    local (ver produtos_db.importar_correcoes_embalagem_remotas e
    importar_de_para_cliente_remoto) — mesmo padrão de reconciliação com
    guarda-rail dos 4 endpoints de sincronização do Salesforce.
    """
    corpo = request.get_json(silent=True) or {}
    forcar = bool(corpo.get("forcar"))

    try:
        linhas_embalagem = servidor_correcoes_cliente.listar_correcoes_embalagem_remoto()
        linhas_de_para = servidor_correcoes_cliente.listar_de_para_cliente_remoto()

        total_embalagem, removidos_embalagem = produtos_db.importar_correcoes_embalagem_remotas(
            linhas_embalagem, forcar=forcar
        )
        total_de_para, removidos_de_para = produtos_db.importar_de_para_cliente_remoto(
            linhas_de_para, forcar=forcar
        )
    except ValueError as e:
        logger.warning("Sincronização de correções centrais abortada: %s", e)
        return {
            "success": False,
            "error": {"code": "RECONCILIACAO_ABORTADA", "message": str(e)},
        }, 409

    logger.info(
        "Sincronização de correções centrais concluída: %d correção(ões) de embalagem (%d removida(s)), "
        "%d de/para(s) (%d removido(s)).",
        total_embalagem, removidos_embalagem, total_de_para, removidos_de_para,
    )
    return {
        "success": True,
        "totalCorrecoesEmbalagem": total_embalagem,
        "totalCorrecoesEmbalagemRemovidas": removidos_embalagem,
        "totalDePara": total_de_para,
        "totalDeParaRemovidos": removidos_de_para,
    }


@app.post("/cadastro/produtos")
def cadastro_produtos():
    arquivo = request.files.get("arquivo")
    if not arquivo or not arquivo.filename:
        return {"ok": False, "mensagem": "Nenhum arquivo enviado."}, 400

    try:
        total = produtos_db.importar_produtos(arquivo.read())
        logger.info("Cadastro de produtos atualizado: %d linha(s) importada(s) de %s", total, arquivo.filename)
        return {"ok": True, "mensagem": f"{total} produto(s) importado(s) com sucesso."}
    except produtos_db.ImportacaoDuplicadaError as e:
        logger.warning("Importação de produtos recusada (%s): %s", arquivo.filename, e)
        return {"ok": False, "mensagem": str(e)}, 409
    except Exception as e:
        logger.error("Falha ao importar cadastro de produtos (%s): %s", arquivo.filename, e)
        return {"ok": False, "mensagem": f"Erro ao importar: {e}"}, 400


@app.post("/cadastro/clientes")
def cadastro_clientes():
    arquivo = request.files.get("arquivo")
    if not arquivo or not arquivo.filename:
        return {"ok": False, "mensagem": "Nenhum arquivo enviado."}, 400

    try:
        total = produtos_db.importar_clientes(arquivo.read())
        logger.info("Relação cliente/tabela de preço atualizada: %d linha(s) importada(s) de %s", total, arquivo.filename)
        return {"ok": True, "mensagem": f"{total} cliente(s) importado(s) com sucesso."}
    except Exception as e:
        logger.error("Falha ao importar relação cliente/tabela de preço (%s): %s", arquivo.filename, e)
        return {"ok": False, "mensagem": f"Erro ao importar: {e}"}, 400


@app.get("/api/salesforce/status")
def salesforce_status():
    """Configuração que o JS de /cadastro precisa para falar com a extensão.

    Não checa se o Salesforce está conectado agora — isso só o navegador
    sabe, via a extensão. Aqui só devolvemos o que o Flask sabe: se a
    integração está configurada (ID da extensão presente) e qual SOQL de
    teste usar (centralizada em salesforce/queries.py).
    """
    extension_id = salesforce_config.obter_extension_id()
    return {
        "configured": bool(extension_id),
        "extensionId": extension_id or None,
        "testQuery": QUERY_TESTE_PRODUTOS,
        "syncQuery": obter_query_produtos(),
        "clientesQuery": obter_query_clientes(),
        "vendedoresQuery": obter_query_vendedores(),
        "condicoesPagamentoQuery": obter_query_condicoes_pagamento(),
    }


@app.post("/api/salesforce/extension-id")
def salesforce_salvar_extension_id():
    """Salva o ID da extensão configurado pelo usuário final em /cadastro
    (colado depois de clicar no ícone da extensão, que copia o ID).
    """
    corpo = request.get_json(silent=True) or {}
    valor = corpo.get("extensionId")

    try:
        salvo = salesforce_config.salvar_extension_id(valor)
    except ValueError as e:
        return {"success": False, "error": {"code": "INVALID_REQUEST", "message": str(e)}}, 400

    logger.info("ID da extensão Salesforce Connector configurado manualmente.")
    return {"success": True, "extensionId": salvo}


@app.post("/api/salesforce/query")
def salesforce_atualizar_query():
    """Salva uma SOQL customizada para a sincronização de produtos, usada a
    partir da próxima chamada de /api/salesforce/status (e, portanto, pelos
    botões de teste/sincronização em /cadastro).
    """
    corpo = request.get_json(silent=True) or {}
    soql = corpo.get("soql")

    try:
        salvar_query_produtos(soql)
    except ValueError as e:
        return {"success": False, "error": {"code": "INVALID_REQUEST", "message": str(e)}}, 400

    logger.info("Consulta SOQL de sincronização de produtos atualizada manualmente.")
    return {"success": True, "syncQuery": obter_query_produtos()}


@app.post("/api/salesforce/query/reset")
def salesforce_restaurar_query():
    """Descarta a SOQL customizada e volta ao padrão de fábrica."""
    query_padrao = restaurar_query_padrao()
    logger.info("Consulta SOQL de sincronização de produtos restaurada para o padrão.")
    return {"success": True, "syncQuery": query_padrao}


@app.post("/api/salesforce/query-clientes")
def salesforce_atualizar_query_clientes():
    """Salva uma SOQL customizada para a sincronização de clientes (relação
    CNPJ/tabela de preço), usada pelo botão "Atualizar Tabela do Cliente".
    """
    corpo = request.get_json(silent=True) or {}
    soql = corpo.get("soql")

    try:
        salvar_query_clientes(soql)
    except ValueError as e:
        return {"success": False, "error": {"code": "INVALID_REQUEST", "message": str(e)}}, 400

    logger.info("Consulta SOQL de sincronização de clientes atualizada manualmente.")
    return {"success": True, "clientesQuery": obter_query_clientes()}


@app.post("/api/salesforce/query-clientes/reset")
def salesforce_restaurar_query_clientes():
    """Descarta a SOQL de clientes customizada e volta ao padrão de fábrica."""
    query_padrao = restaurar_query_clientes_padrao()
    logger.info("Consulta SOQL de sincronização de clientes restaurada para o padrão.")
    return {"success": True, "clientesQuery": query_padrao}


@app.post("/api/salesforce/query-vendedores")
def salesforce_atualizar_query_vendedores():
    """Salva uma SOQL customizada para a sincronização de vendedores por
    cliente, usada pelo botão "Atualizar Vendedores".
    """
    corpo = request.get_json(silent=True) or {}
    soql = corpo.get("soql")

    try:
        salvar_query_vendedores(soql)
    except ValueError as e:
        return {"success": False, "error": {"code": "INVALID_REQUEST", "message": str(e)}}, 400

    logger.info("Consulta SOQL de sincronização de vendedores atualizada manualmente.")
    return {"success": True, "vendedoresQuery": obter_query_vendedores()}


@app.post("/api/salesforce/query-vendedores/reset")
def salesforce_restaurar_query_vendedores():
    """Descarta a SOQL de vendedores customizada e volta ao padrão de fábrica."""
    query_padrao = restaurar_query_vendedores_padrao()
    logger.info("Consulta SOQL de sincronização de vendedores restaurada para o padrão.")
    return {"success": True, "vendedoresQuery": query_padrao}


@app.post("/api/salesforce/query-condicoes-pagamento")
def salesforce_atualizar_query_condicoes_pagamento():
    """Salva uma SOQL customizada para a sincronização de condições de
    pagamento por cliente, usada pelo botão "Atualizar Condições de Pagamento".
    """
    corpo = request.get_json(silent=True) or {}
    soql = corpo.get("soql")

    try:
        salvar_query_condicoes_pagamento(soql)
    except ValueError as e:
        return {"success": False, "error": {"code": "INVALID_REQUEST", "message": str(e)}}, 400

    logger.info("Consulta SOQL de sincronização de condições de pagamento atualizada manualmente.")
    return {"success": True, "condicoesPagamentoQuery": obter_query_condicoes_pagamento()}


@app.post("/api/salesforce/query-condicoes-pagamento/reset")
def salesforce_restaurar_query_condicoes_pagamento():
    """Descarta a SOQL de condições de pagamento customizada e volta ao padrão de fábrica."""
    query_padrao = restaurar_query_condicoes_pagamento_padrao()
    logger.info("Consulta SOQL de sincronização de condições de pagamento restaurada para o padrão.")
    return {"success": True, "condicoesPagamentoQuery": query_padrao}


@app.post("/api/salesforce/test-query")
def salesforce_test_query():
    """Recebe o resultado que o JS da página já obteve da extensão.

    O Flask não fala com a extensão diretamente (chrome.runtime.sendMessage
    só existe no navegador). Este endpoint só valida/loga o que já veio
    pronto do lado do cliente.
    """
    corpo = request.get_json(silent=True) or {}

    if not corpo.get("success"):
        erro = corpo.get("error") or {"code": "INVALID_REQUEST", "message": "Corpo sem resultado da extensão."}
        logger.warning("Teste de consulta Salesforce falhou no navegador: %s", erro)
        return {"success": False, "error": erro}, 400

    registros = corpo.get("records")
    if not isinstance(registros, list):
        logger.warning("Teste de consulta Salesforce com corpo inválido: %s", corpo)
        return {
            "success": False,
            "error": {"code": "INVALID_REQUEST", "message": "Campo 'records' ausente ou inválido."},
        }, 400

    logger.info("Teste de consulta Salesforce recebido: %d registro(s).", len(registros))
    return {"success": True, "count": len(registros), "records": registros}


@app.post("/api/salesforce/preview-products")
def salesforce_preview_products():
    """Mostra como os registros do Salesforce ficariam como linhas de
    produtos.db, sem gravar nada — usado pela tabela de conferência do
    botão "Testar consulta real de produtos". Mesma transformação
    (salesforce/sync.py) usada de fato por /sync-products.
    """
    corpo = request.get_json(silent=True) or {}

    if not corpo.get("success"):
        erro = corpo.get("error") or {"code": "INVALID_REQUEST", "message": "Corpo sem resultado da extensão."}
        logger.warning("Prévia de produtos Salesforce falhou no navegador: %s", erro)
        return {"success": False, "error": erro}, 400

    registros = corpo.get("records")
    if not isinstance(registros, list):
        return {
            "success": False,
            "error": {"code": "INVALID_REQUEST", "message": "Campo 'records' ausente ou inválido."},
        }, 400

    linhas = transformar_produtos(registros)
    return {
        "success": True,
        "totalProdutosSalesforce": len(registros),
        "totalLinhas": len(linhas),
        "linhas": linhas,
    }


@app.post("/api/salesforce/sync-products")
def salesforce_sync_products():
    """Recebe os produtos já consultados via extensão (soql = syncQuery) e
    faz o upsert em produtos.db. Mesma ressalva de test-query: quem falou
    com a extensão foi o JS da página, não este endpoint.
    """
    corpo = request.get_json(silent=True) or {}

    if not corpo.get("success"):
        erro = corpo.get("error") or {"code": "INVALID_REQUEST", "message": "Corpo sem resultado da extensão."}
        logger.warning("Sincronização de produtos Salesforce falhou no navegador: %s", erro)
        return {"success": False, "error": erro}, 400

    registros = corpo.get("records")
    if not isinstance(registros, list):
        logger.warning("Sincronização de produtos Salesforce com corpo inválido: %s", corpo)
        return {
            "success": False,
            "error": {"code": "INVALID_REQUEST", "message": "Campo 'records' ausente ou inválido."},
        }, 400

    try:
        linhas = transformar_produtos(registros)
        total_gravado, total_removido = produtos_db.importar_produtos_normalizados(
            linhas, reconciliar=True, forcar=bool(corpo.get("forcar"))
        )

        linhas_embalagens = transformar_embalagens_produtos(registros)
        produtos_db.importar_embalagens_produtos(linhas_embalagens)
    except ValueError as e:
        logger.warning("Sincronização de produtos Salesforce abortada: %s", e)
        return {
            "success": False,
            "error": {"code": "RECONCILIACAO_ABORTADA", "message": str(e)},
        }, 409
    except Exception as e:
        logger.error("Falha ao gravar produtos sincronizados do Salesforce: %s", e)
        return {
            "success": False,
            "error": {"code": "DATABASE_ERROR", "message": f"Falha ao gravar no cadastro: {e}"},
        }, 500

    logger.info(
        "Sincronização de produtos Salesforce concluída: %d produto(s) recebido(s), %d linha(s) gravada(s), "
        "%d removida(s), %d embalagem(ns) gravada(s).",
        len(registros), total_gravado, total_removido, len(linhas_embalagens),
    )
    return {
        "success": True,
        "totalProdutosSalesforce": len(registros),
        "totalLinhasGravadas": total_gravado,
        "totalLinhasRemovidas": total_removido,
    }


@app.post("/api/salesforce/sync-clients")
def salesforce_sync_clients():
    """Recebe os clientes (CNPJ + catálogo de preços) já consultados via
    extensão (soql = clientesQuery) e faz o upsert em clientes_tabela_preco.
    Mesma ressalva dos demais endpoints: quem falou com a extensão foi o JS
    da página, não este endpoint.
    """
    corpo = request.get_json(silent=True) or {}

    if not corpo.get("success"):
        erro = corpo.get("error") or {"code": "INVALID_REQUEST", "message": "Corpo sem resultado da extensão."}
        logger.warning("Sincronização de clientes Salesforce falhou no navegador: %s", erro)
        return {"success": False, "error": erro}, 400

    registros = corpo.get("records")
    if not isinstance(registros, list):
        logger.warning("Sincronização de clientes Salesforce com corpo inválido: %s", corpo)
        return {
            "success": False,
            "error": {"code": "INVALID_REQUEST", "message": "Campo 'records' ausente ou inválido."},
        }, 400

    try:
        linhas = transformar_clientes(registros)
        total_gravado, total_removido = produtos_db.importar_clientes_normalizados(
            linhas, reconciliar=True, forcar=bool(corpo.get("forcar"))
        )
    except ValueError as e:
        logger.warning("Sincronização de clientes Salesforce abortada: %s", e)
        return {
            "success": False,
            "error": {"code": "RECONCILIACAO_ABORTADA", "message": str(e)},
        }, 409
    except Exception as e:
        logger.error("Falha ao gravar clientes sincronizados do Salesforce: %s", e)
        return {
            "success": False,
            "error": {"code": "DATABASE_ERROR", "message": f"Falha ao gravar a relação cliente/tabela: {e}"},
        }, 500

    logger.info(
        "Sincronização de clientes Salesforce concluída: %d conta(s) recebida(s), %d linha(s) gravada(s), "
        "%d removida(s).",
        len(registros), total_gravado, total_removido,
    )
    return {
        "success": True,
        "totalContasSalesforce": len(registros),
        "totalLinhasGravadas": total_gravado,
        "totalLinhasRemovidas": total_removido,
    }


@app.post("/api/salesforce/sync-sellers")
def salesforce_sync_sellers():
    """Recebe os vendedores por cliente já consultados via extensão
    (soql = vendedoresQuery) e faz o upsert em vendedores_cliente. Mesma
    ressalva dos demais endpoints: quem falou com a extensão foi o JS da
    página, não este endpoint.
    """
    corpo = request.get_json(silent=True) or {}

    if not corpo.get("success"):
        erro = corpo.get("error") or {"code": "INVALID_REQUEST", "message": "Corpo sem resultado da extensão."}
        logger.warning("Sincronização de vendedores Salesforce falhou no navegador: %s", erro)
        return {"success": False, "error": erro}, 400

    registros = corpo.get("records")
    if not isinstance(registros, list):
        logger.warning("Sincronização de vendedores Salesforce com corpo inválido: %s", corpo)
        return {
            "success": False,
            "error": {"code": "INVALID_REQUEST", "message": "Campo 'records' ausente ou inválido."},
        }, 400

    try:
        linhas = transformar_vendedores(registros)
        total_gravado, total_removido = produtos_db.importar_vendedores_normalizados(
            linhas, reconciliar=True, forcar=bool(corpo.get("forcar")), origem="salesforce"
        )
    except ValueError as e:
        logger.warning("Sincronização de vendedores Salesforce abortada: %s", e)
        return {
            "success": False,
            "error": {"code": "RECONCILIACAO_ABORTADA", "message": str(e)},
        }, 409
    except Exception as e:
        logger.error("Falha ao gravar vendedores sincronizados do Salesforce: %s", e)
        return {
            "success": False,
            "error": {"code": "DATABASE_ERROR", "message": f"Falha ao gravar os vendedores: {e}"},
        }, 500

    logger.info(
        "Sincronização de vendedores Salesforce concluída: %d registro(s) recebido(s), %d linha(s) gravada(s), "
        "%d removida(s).",
        len(registros), total_gravado, total_removido,
    )
    return {
        "success": True,
        "totalRegistrosSalesforce": len(registros),
        "totalLinhasGravadas": total_gravado,
        "totalLinhasRemovidas": total_removido,
    }


@app.post("/api/salesforce/sync-payment-terms")
def salesforce_sync_payment_terms():
    """Recebe as condições de pagamento por cliente já consultadas via
    extensão (soql = condicoesPagamentoQuery) e faz o upsert em
    condicoes_pagamento_cliente. Mesma ressalva dos demais endpoints: quem
    falou com a extensão foi o JS da página, não este endpoint.
    """
    corpo = request.get_json(silent=True) or {}

    if not corpo.get("success"):
        erro = corpo.get("error") or {"code": "INVALID_REQUEST", "message": "Corpo sem resultado da extensão."}
        logger.warning("Sincronização de condições de pagamento Salesforce falhou no navegador: %s", erro)
        return {"success": False, "error": erro}, 400

    registros = corpo.get("records")
    if not isinstance(registros, list):
        logger.warning("Sincronização de condições de pagamento Salesforce com corpo inválido: %s", corpo)
        return {
            "success": False,
            "error": {"code": "INVALID_REQUEST", "message": "Campo 'records' ausente ou inválido."},
        }, 400

    try:
        linhas = transformar_condicoes_pagamento(registros)
        total_gravado, total_removido = produtos_db.importar_condicoes_pagamento_normalizadas(
            linhas, reconciliar=True, forcar=bool(corpo.get("forcar"))
        )
    except ValueError as e:
        logger.warning("Sincronização de condições de pagamento Salesforce abortada: %s", e)
        return {
            "success": False,
            "error": {"code": "RECONCILIACAO_ABORTADA", "message": str(e)},
        }, 409
    except Exception as e:
        logger.error("Falha ao gravar condições de pagamento sincronizadas do Salesforce: %s", e)
        return {
            "success": False,
            "error": {"code": "DATABASE_ERROR", "message": f"Falha ao gravar as condições de pagamento: {e}"},
        }, 500

    logger.info(
        "Sincronização de condições de pagamento Salesforce concluída: %d registro(s) recebido(s), "
        "%d linha(s) gravada(s), %d removida(s).",
        len(registros), total_gravado, total_removido,
    )
    return {
        "success": True,
        "totalRegistrosSalesforce": len(registros),
        "totalLinhasGravadas": total_gravado,
        "totalLinhasRemovidas": total_removido,
    }


def _extrair_cnpjs_da_query() -> list[str]:
    """Lê `cnpjs` (lista separada por vírgula) ou `cnpj` (valor único, para
    compatibilidade) da query string.
    """
    cnpjs_param = request.args.get("cnpjs") or request.args.get("cnpj") or ""
    return [cnpj for cnpj in cnpjs_param.split(",") if cnpj]


@app.get("/api/vendedores")
def api_listar_vendedores():
    """Vendedores disponíveis para um cliente — usado pelo modal de geração
    de arquivos em /. Aceita `cnpjs` (vários CNPJs separados por vírgula,
    usado quando o lote tem filiais da mesma raiz — ver `identificar_pedidos`)
    ou `cnpj` (um único valor).
    """
    cnpjs = _extrair_cnpjs_da_query()
    if not cnpjs:
        return {"ok": False, "mensagem": "Parâmetro 'cnpjs' é obrigatório."}, 400

    vendedores = produtos_db.listar_vendedores_varios(cnpjs)
    return {"ok": True, "vendedores": vendedores}


@app.post("/api/vendedores")
def api_cadastrar_vendedor_manual():
    """Cadastra manualmente um vendedor para um ou mais CNPJs — usado pelo
    modal de geração de arquivos em / quando o vendedor certo não veio da
    sincronização com o Salesforce (ou ela nunca rodou). Grava na mesma
    tabela que a sincronização usa (vendedores_cliente, via
    importar_vendedores_normalizados), então fica disponível nas próximas
    gerações também, não só nesta — não é um valor avulso só pra essa vez.
    """
    dados = request.get_json(silent=True) or {}
    cnpjs = [str(cnpj).strip() for cnpj in (dados.get("cnpjs") or []) if str(cnpj).strip()]
    codigo_vendedor = str(dados.get("codigo_vendedor") or "").strip()
    nome_vendedor = str(dados.get("nome_vendedor") or "").strip()

    if not cnpjs:
        return {"ok": False, "mensagem": "Informe ao menos um CNPJ."}, 400
    if not codigo_vendedor:
        return {"ok": False, "mensagem": "Informe o código do vendedor."}, 400

    linhas = [
        {"cnpj": cnpj, "codigo_vendedor": codigo_vendedor, "nome_vendedor": nome_vendedor or None}
        for cnpj in cnpjs
    ]
    produtos_db.importar_vendedores_normalizados(linhas)
    logger.info(
        "Vendedor cadastrado manualmente: %s (%s) para %d CNPJ(s).",
        codigo_vendedor, nome_vendedor or "sem nome", len(cnpjs),
    )

    vendedores = produtos_db.listar_vendedores_varios(cnpjs)
    return {"ok": True, "vendedores": vendedores}


@app.get("/api/condicoes-pagamento")
def api_listar_condicoes_pagamento():
    """Condições de pagamento disponíveis para um cliente — usado pelo
    modal de geração de arquivos em /. Aceita `cnpjs` (vários CNPJs
    separados por vírgula) ou `cnpj` (um único valor), mesmo padrão de
    `/api/vendedores`.
    """
    cnpjs = _extrair_cnpjs_da_query()
    if not cnpjs:
        return {"ok": False, "mensagem": "Parâmetro 'cnpjs' é obrigatório."}, 400

    condicoes = produtos_db.listar_condicoes_pagamento_varios(cnpjs)
    return {"ok": True, "condicoesPagamento": condicoes}


def _raiz_cnpj(cnpj: str) -> str:
    """Primeiros 8 dígitos do CNPJ — identifica a empresa (matriz),
    independente da filial (os 4 dígitos seguintes) e do dígito verificador.
    """
    return cnpj[:8]


@app.post("/api/pasta-pedidos/identificar")
def api_pasta_pedidos_identificar():
    """Identifica número do pedido, CNPJ, razão social, data de emissão e
    valor total de cada arquivo enviado — usado só pela pré-visualização
    da pasta escolhida em
    index.html (seção "Importar de uma pasta"), bem diferente de
    /identificar-pedidos: aqui NUNCA se recusa o lote inteiro por causa
    de uma empresa diferente ou de um arquivo com erro — cada arquivo (e
    cada pedido dentro de um PDF multi-pedido) é reportado individualmente,
    com erro ou não, porque o objetivo é só mostrar o que tem na pasta
    antes mesmo de decidir o que processar.
    """
    arquivos = request.files.getlist("arquivos")
    resultado_por_arquivo = {}

    for arquivo in arquivos:
        if not arquivo.filename:
            continue

        nome = arquivo.filename
        if not nome.lower().endswith((".eml", ".msg", ".pdf")):
            resultado_por_arquivo[nome] = {"ok": False, "erro": "Tipo de arquivo não suportado."}
            continue

        conteudo = arquivo.read()
        resultado = parsear_arquivo_pedido(nome, conteudo)

        if not resultado["ok"]:
            resultado_por_arquivo[nome] = {"ok": False, "erro": resultado["erro"]}
            continue

        resultado_por_arquivo[nome] = {
            "ok": True,
            "pedidos": [
                {
                    "numeroPedido": pedido["numero_pedido"],
                    "cnpj": pedido["cnpj_cliente"],
                    "razaoSocial": pedido.get("razao_social", ""),
                    "dataEmissao": pedido.get("data_emissao", ""),
                    "valorTotalPedido": pedido.get("valor_total_pedido"),
                }
                for pedido in resultado["pedidos"]
            ],
        }

    return {"ok": True, "arquivos": resultado_por_arquivo}


@app.post("/identificar-pedidos")
def identificar_pedidos():
    """Pré-identifica número do pedido e CNPJ de cada arquivo selecionado,
    sem gerar planilha nenhuma — usado pelo modal de geração de arquivos
    para saber quais pedidos existem no lote e de quais clientes são, antes
    de carregar vendedores/condições de pagamento disponíveis.

    Recusa o lote se detectar mais de uma empresa (raiz de CNPJ, os 8
    primeiros dígitos) entre os arquivos: vendedor e condição de pagamento
    são escolhidos por empresa, não por pedido individual, então um lote
    misturando empresas diferentes não tem uma resposta correta única para
    "qual cliente". Filiais da mesma empresa (mesma raiz, CNPJ completo
    diferente) são permitidas no mesmo lote — ver DOCUMENTACAO_TECNICA.md,
    seção 6.1.
    """
    arquivos = request.files.getlist("arquivos")
    arquivos_validos = [arquivo for arquivo in arquivos if arquivo.filename]

    if not arquivos_validos:
        return {"ok": False, "mensagem": "Nenhum arquivo .eml, .msg ou .pdf foi enviado."}, 400

    pedidos = []
    erros = []
    cnpjs_encontrados = set()

    for arquivo in arquivos_validos:
        nome = arquivo.filename
        nome_lower = nome.lower()

        if not nome_lower.endswith((".eml", ".msg", ".pdf")):
            erros.append({"arquivo": nome, "mensagem": "Tipo de arquivo não suportado (use .eml, .msg ou .pdf)."})
            continue

        conteudo = arquivo.read()
        resultado = parsear_arquivo_pedido(nome, conteudo)

        if not resultado["ok"]:
            erros.append({"arquivo": nome, "mensagem": resultado["erro"]})
            continue

        # Um .pdf pode trazer vários pedidos (um por filial) — um .eml/.msg
        # sempre traz só um, mas a lista unifica os dois casos.
        for pedido in resultado["pedidos"]:
            if not pedido["itens"]:
                erros.append({"arquivo": nome, "mensagem": "Nenhum item de pedido foi encontrado no arquivo."})
                continue

            pedidos.append({"arquivo": nome, "numeroPedido": pedido["numero_pedido"], "cnpj": pedido["cnpj_cliente"]})
            cnpjs_encontrados.add(pedido["cnpj_cliente"])

    if not pedidos:
        return {
            "ok": False,
            "mensagem": "Nenhum arquivo pôde ser identificado.",
            "erros": erros,
        }, 400

    raizes_encontradas = {_raiz_cnpj(cnpj) for cnpj in cnpjs_encontrados}

    if len(raizes_encontradas) > 1 and not app_config.permitir_multiplas_empresas_no_lote():
        return {
            "ok": False,
            "mensagem": (
                "Os arquivos selecionados pertencem a empresas diferentes "
                f"({', '.join(sorted(cnpjs_encontrados))}). Selecione arquivos de uma única empresa "
                "(mesma raiz de CNPJ) por vez, ou habilite \"Permitir misturar empresas diferentes "
                "no mesmo lote\" em Configurações."
            ),
        }, 409

    cnpjs_ordenados = sorted(cnpjs_encontrados)
    return {
        "ok": True,
        # Determinístico: sempre o primeiro da lista ordenada, nunca
        # next(iter(set)) — a ordem de iteração de um set depende do hash
        # (varia entre processos), então "cnpj" podia divergir de
        # cnpjs[0] sem nenhuma mudança real nos dados.
        "cnpj": cnpjs_ordenados[0],
        "cnpjs": cnpjs_ordenados,
        "pedidos": pedidos,
        "erros": erros,
    }


@app.post("/processar")
def processar():
    arquivos = request.files.getlist("arquivos")
    arquivos_validos = [arquivo for arquivo in arquivos if arquivo.filename]

    logger.info(
        "Requisição recebida de %s: %d arquivo(s) enviado(s)",
        request.remote_addr,
        len(arquivos_validos),
    )

    if not arquivos_validos:
        logger.warning("Requisição sem arquivos válidos.")
        return "Nenhum arquivo .eml, .msg ou .pdf foi enviado.", 400

    if produtos_db.cadastro_produtos_desatualizado():
        info = produtos_db.info_cadastro_produtos()
        if info["ultima_importacao"] is None:
            motivo = "o cadastro de produtos nunca foi importado"
        else:
            motivo = f"a última importação foi há {info['horas_desde']:.1f}h (limite: {produtos_db.LIMITE_HORAS_CADASTRO_PRODUTOS}h)"
        logger.warning("Requisição recusada: cadastro de produtos desatualizado (%s).", motivo)
        return (
            f"Cadastro de produtos desatualizado: {motivo}. "
            "Atualize o cadastro em /cadastro antes de gerar pedidos.",
            409,
        )

    vendedor = (request.form.get("vendedor") or "").strip()
    if not vendedor:
        logger.warning("Requisição recusada: vendedor não informado.")
        return "Vendedor não informado. Selecione um vendedor antes de gerar os arquivos.", 400

    aplicar_condicao_para_todos = (request.form.get("aplicar_condicao_para_todos", "true") or "true").lower() == "true"
    manter_divergencia_preco = (request.form.get("manter_divergencia_preco", "false") or "false").lower() == "true"
    juntar_pedidos_em_um_arquivo = (request.form.get("juntar_pedidos_em_um_arquivo", "false") or "false").lower() == "true"

    condicao_pagamento_unica = None
    condicoes_por_pedido = {}

    if aplicar_condicao_para_todos:
        condicao_pagamento_unica = (request.form.get("condicao_pagamento") or "").strip()
        if not condicao_pagamento_unica:
            logger.warning("Requisição recusada: condição de pagamento não informada.")
            return (
                "Condição de pagamento não informada. Selecione uma condição de pagamento antes de gerar os arquivos.",
                400,
            )
    else:
        try:
            condicoes_por_pedido = json.loads(request.form.get("condicoes_por_pedido") or "{}")
        except ValueError:
            condicoes_por_pedido = None

        if not isinstance(condicoes_por_pedido, dict):
            logger.warning("Requisição recusada: condicoes_por_pedido em formato inválido.")
            return "Condições de pagamento por pedido em formato inválido.", 400

    arquivos_lidos = [(arquivo.filename, arquivo.read()) for arquivo in arquivos_validos]

    with _JOBS_LOCK:
        _limpar_jobs_antigos()
        job_id = uuid.uuid4().hex
        _JOBS[job_id] = {
            "processados": 0,
            "total": len(arquivos_lidos),
            "concluido": False,
            "erro": None,
            "erro_status": None,
            "resultado": None,
            "nome_arquivo": None,
            "mimetype": None,
            "criado_em": time.time(),
        }

    thread = threading.Thread(
        target=_executar_processamento_pedidos,
        args=(
            job_id,
            arquivos_lidos,
            vendedor,
            aplicar_condicao_para_todos,
            condicao_pagamento_unica,
            condicoes_por_pedido,
            manter_divergencia_preco,
            juntar_pedidos_em_um_arquivo,
        ),
        daemon=True,
    )
    thread.start()

    return {"ok": True, "job_id": job_id, "total": len(arquivos_lidos)}, 202


def _finalizar_job(job_id: str, **campos) -> None:
    with _JOBS_LOCK:
        job = _JOBS.get(job_id)
        if job is not None:
            job.update(campos, concluido=True)


def _executar_processamento_pedidos(
    job_id,
    arquivos_lidos,
    vendedor,
    aplicar_condicao_para_todos,
    condicao_pagamento_unica,
    condicoes_por_pedido,
    manter_divergencia_preco,
    juntar_pedidos_em_um_arquivo,
):
    """Roda em uma thread separada da requisição HTTP que a disparou —
    permite que o navegador consulte o progresso (/processar-status) sem
    esperar o lote inteiro terminar. Qualquer saída deste laço precisa
    passar por _finalizar_job, nunca por um `return` simples, senão o
    polling do navegador fica esperando para sempre."""
    try:
        arquivos_saida = []
        nomes_arquivos = set()
        erros = []
        avisos = []
        total_itens = 0

        # Usados só quando juntar_pedidos_em_um_arquivo=True — acumula os
        # itens de TODOS os pedidos pra gerar uma única planilha de Pedido
        # no final do laço, em vez de uma por pedido. A Falta continua
        # sendo gerada por pedido de qualquer forma (ver dentro do laço).
        itens_combinados = []
        mantidos_combinados = []
        ajustados_combinados = []
        validacoes_combinadas = []
        cnpj_para_arquivo_combinado = None

        # Saldo de estoque COMPARTILHADO entre todos os pedidos deste lote
        # (chave: id_externo do produto) — sem isso, dois pedidos pedindo o
        # mesmo produto são avaliados cada um contra o estoque "cheio" do
        # cadastro, prometendo o mesmo estoque duas vezes. Inicializado sob
        # demanda (primeira vez que o produto aparece no lote) com o valor
        # do cadastro; descontado conforme cada item é decidido (export
        # completo, ajuste de 98%, ou corte total — zero). Só vale durante
        # este processamento; nunca persiste entre lotes.
        estoque_remanescente_lote: dict[str, float] = {}

        # ---- Fase 1: extração em paralelo (processos separados) ----
        # extrair_itens_do_email concentra quase todo o tempo de um .msg
        # real (de-encapsulação de corpo RTF — CPU pura, presa ao GIL), e
        # threads não ajudam nisso. Só essa etapa roda em processos
        # separados; a resolução no cadastro (SQLite) e a geração das
        # planilhas seguem seriais na Fase 2, abaixo — já são rápidas
        # (<1s por arquivo) e não valem a complicação de paralelizar.
        arquivos_para_extrair = []
        for nome, conteudo in arquivos_lidos:
            if not nome.lower().endswith((".eml", ".msg", ".pdf")):
                logger.warning("Arquivo rejeitado (extensão não suportada): %s", nome)
                erros.append((nome, "Tipo de arquivo não suportado (use .eml, .msg ou .pdf)."))
                with _JOBS_LOCK:
                    _JOBS[job_id]["processados"] += 1
                continue
            arquivos_para_extrair.append((nome, conteudo))

        resultados_extracao = {}
        if arquivos_para_extrair:
            max_workers = min(len(arquivos_para_extrair), os.cpu_count() or 4)
            with ProcessPoolExecutor(max_workers=max_workers) as pool:
                futuros = {
                    pool.submit(parsear_arquivo_pedido, nome, conteudo): nome
                    for nome, conteudo in arquivos_para_extrair
                }
                for futuro in as_completed(futuros):
                    resultado = futuro.result()
                    resultados_extracao[resultado["nome"]] = resultado
                    with _JOBS_LOCK:
                        _JOBS[job_id]["processados"] += 1

        # ---- Fase 2: resolução no cadastro + geração das planilhas (serial) ----
        # Um .pdf pode trazer vários pedidos num arquivo só (ver
        # parsear_arquivo_pedido/extrair_itens_de_pdf) — por isso o laço é
        # por PEDIDO, não por arquivo: uma falha na extração vira um erro
        # só pro arquivo inteiro, mas cada pedido extraído é processado
        # (resolução + planilha) de forma independente dos outros.
        for nome, _conteudo in arquivos_para_extrair:
            resultado_extracao = resultados_extracao[nome]

            if not resultado_extracao["ok"]:
                logger.error("Falha ao processar %s: %s", nome, resultado_extracao["erro"])
                erros.append((nome, resultado_extracao["erro"]))
                continue

            for pedido_extraido in resultado_extracao["pedidos"]:
                numero_pedido = pedido_extraido["numero_pedido"]
                cnpj_cliente = pedido_extraido["cnpj_cliente"]
                itens = pedido_extraido["itens"]

                if not itens:
                    logger.warning("Pedido sem itens: %s (arquivo %s)", numero_pedido, nome)
                    erros.append((nome, f"Pedido {numero_pedido}: nenhum item de pedido foi encontrado."))
                    continue

                try:
                    if aplicar_condicao_para_todos:
                        condicao_pagamento = condicao_pagamento_unica
                    else:
                        condicao_pagamento = str(condicoes_por_pedido.get(numero_pedido) or "").strip()
                        if not condicao_pagamento:
                            logger.warning("Requisição recusada: pedido %s sem condição de pagamento.", numero_pedido)
                            _finalizar_job(
                                job_id,
                                erro=(
                                    "Não foi possível gerar os arquivos.\n\n"
                                    f"O pedido {numero_pedido} está sem condição de pagamento.\n"
                                    "Selecione uma condição de pagamento para continuar."
                                ),
                                erro_status=400,
                            )
                            return

                    for item in itens:
                        item["vendedor"] = vendedor
                        item["condicao_pagamento"] = condicao_pagamento

                    validacoes = None
                    if produtos_db.cadastro_disponivel():
                        validacoes = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente)

                    arquivo_saida = gerar_nome_arquivo_pedido(
                        numero_pedido, cnpj_cliente, nomes_arquivos, pedido_extraido.get("razao_social", "")
                    )
                    itens_exportados = itens
                    mantidos_exportados = None
                    ajustados_exportados = None
                    validacoes_exportadas = None
                    valores_totais_exportados = None
                    if validacoes:
                        itens_exportados = []
                        mantidos_exportados = []
                        ajustados_exportados = []
                        validacoes_exportadas = []
                        valores_totais_exportados = []
                        for item, validacao in zip(itens, validacoes):
                            if validacao.get("encontrado") and validacao.get("id_externo"):
                                # Grava na planilha o código validado do cadastro, não o
                                # texto bruto extraído do e-mail — evita que uma Ref com
                                # erro de digitação (ex.: "O" em vez de "0") saia errada
                                # mesmo quando a resolução deu certo.
                                item["produto"] = validacao["id_externo"]

                            # Antes de avaliar a crítica, troca o estoque "cheio" do
                            # cadastro pelo saldo já descontado pelos pedidos
                            # anteriores deste mesmo lote (ver estoque_remanescente_lote
                            # acima). Muda o dict `validacao` NO LUGAR (não uma cópia) —
                            # é o mesmo objeto reaproveitado mais abaixo por
                            # calcular_linhas_critica/criar_planilha_faltas, então os
                            # dois continuam concordando sobre quanto estoque havia.
                            chave_estoque = validacao.get("id_externo")
                            if chave_estoque is not None:
                                if chave_estoque not in estoque_remanescente_lote:
                                    estoque_remanescente_lote[chave_estoque] = validacao.get("estoque")
                                validacao["estoque"] = estoque_remanescente_lote[chave_estoque]

                            eh_falta, _critica, mantido, quantidade_ajustada = avaliar_falta(
                                item, validacao, manter_divergencia_preco
                            )

                            if chave_estoque is not None and estoque_remanescente_lote[chave_estoque] is not None:
                                if quantidade_ajustada is not None:
                                    quantidade_consumida = quantidade_ajustada
                                elif not eh_falta or mantido:
                                    quantidade_consumida = item.get("quantidade") or 0
                                else:
                                    quantidade_consumida = 0
                                estoque_remanescente_lote[chave_estoque] -= quantidade_consumida

                            if eh_falta and not mantido and quantidade_ajustada is None:
                                continue

                            # Emb/Quantidade podem precisar de conversão (produto
                            # que não vende em UN — ver escolher_embalagem_exportacao).
                            # Grava numa CÓPIA, nunca no item original: ele é
                            # compartilhado com a planilha de Falta (gerada mais
                            # abaixo a partir de `itens`, não de `itens_exportados`),
                            # que precisa continuar mostrando a quantidade pedida
                            # em UN pra "Valor Total Pedido" bater.
                            item_exportado = item
                            if quantidade_ajustada is not None:
                                # Estoque parcial (ver avaliar_falta): exporta a
                                # quantidade já reduzida, não a solicitada — a
                                # conversão de embalagem abaixo precisa rodar
                                # sobre ela, não sobre a original.
                                item_exportado = dict(item)
                                item_exportado["quantidade"] = quantidade_ajustada

                            # Valor pro histórico (ver registrar_pedido_processado)
                            # precisa ser calculado ANTES da conversão de
                            # embalagem abaixo poder trocar "quantidade" pelo
                            # número de caixas/dúzias — "preco_pedido" é sempre
                            # por UN (como veio no e-mail/PDF), então usar a
                            # quantidade já convertida subestimaria o valor em
                            # até <fator de conversão> vezes (bug real: um item
                            # exportado como "6 CX" tinha valor calculado como
                            # 6 * preço por UN, em vez de 72 * preço por UN).
                            quantidade_para_valor = item_exportado.get("quantidade")
                            preco_pedido_item = item_exportado.get("preco_pedido")
                            valor_total_item = (
                                quantidade_para_valor * preco_pedido_item
                                if quantidade_para_valor is not None and preco_pedido_item is not None
                                else None
                            )

                            if validacao.get("encontrado"):
                                emb, quantidade, _critica_embalagem = escolher_embalagem_exportacao(
                                    item_exportado.get("quantidade"), validacao.get("estoque"), validacao.get("embalagens") or []
                                )
                                if emb is not None and (emb != item_exportado.get("emb") or quantidade != item_exportado.get("quantidade")):
                                    if item_exportado is item:
                                        item_exportado = dict(item)
                                    item_exportado["emb"] = emb
                                    item_exportado["quantidade"] = quantidade

                            itens_exportados.append(item_exportado)
                            mantidos_exportados.append(mantido)
                            ajustados_exportados.append(quantidade_ajustada is not None)
                            validacoes_exportadas.append(validacao)
                            valores_totais_exportados.append(valor_total_item)

                    nome_falta = gerar_nome_arquivo_critica(
                        numero_pedido, cnpj_cliente, pedido_extraido.get("razao_social", "")
                    )

                    if itens_exportados:
                        for item in itens_exportados:
                            # Grava o número do pedido no próprio item — é o
                            # que permite misturar itens de pedidos diferentes
                            # numa planilha combinada (ver linha_da_planilha).
                            item["numero_pedido"] = numero_pedido

                        if juntar_pedidos_em_um_arquivo:
                            itens_combinados.extend(itens_exportados)
                            # Preenche com None/False quando este pedido não
                            # teve validações (cadastro indisponível) — mantém
                            # as 4 listas sempre do mesmo tamanho, mesmo que
                            # outro pedido do mesmo lote tenha tido validações
                            # (cadastro é checado por pedido, então em teoria
                            # pode mudar no meio de um lote grande).
                            if validacoes_exportadas:
                                validacoes_combinadas.extend(validacoes_exportadas)
                                mantidos_combinados.extend(mantidos_exportados)
                                ajustados_combinados.extend(ajustados_exportados)
                            else:
                                validacoes_combinadas.extend([None] * len(itens_exportados))
                                mantidos_combinados.extend([False] * len(itens_exportados))
                                ajustados_combinados.extend([False] * len(itens_exportados))
                            if cnpj_para_arquivo_combinado is None:
                                cnpj_para_arquivo_combinado = cnpj_cliente
                        else:
                            buffer = criar_planilha_pedido(
                                itens_exportados,
                                numero_pedido,
                                validacoes=validacoes_exportadas,
                                mantidos_por_divergencia=mantidos_exportados,
                                ajustados_por_estoque=ajustados_exportados,
                            )
                            arquivos_saida.append((arquivo_saida, buffer))
                        total_itens += len(itens_exportados)
                    else:
                        # Todos os itens foram cortados pra Falta — gerar um
                        # Pedido só com cabeçalho e zero linhas não ajuda
                        # ninguém, então não geramos. Precisa ficar rastreável
                        # mesmo assim (ver avisos.txt mais abaixo e o log).
                        logger.warning(
                            "Pedido %s (CNPJ %s, arquivo %s): todos os itens foram para Falta — nenhum Pedido gerado.",
                            numero_pedido, cnpj_cliente, nome,
                        )
                        avisos.append((nome, numero_pedido, cnpj_cliente, nome_falta))

                    if validacoes:
                        faltas = criar_planilha_faltas(
                            numero_pedido, itens, validacoes, manter_divergencia_preco=manter_divergencia_preco
                        )
                        tem_faltas = any(
                            avaliar_falta(item, validacao, manter_divergencia_preco)[0]
                            for item, validacao in zip(itens, validacoes)
                        )
                        if tem_faltas:
                            arquivos_saida.append((nome_falta, faltas))

                    try:
                        itens_pedido_historico = []
                        for indice, item in enumerate(itens_exportados):
                            validacao_item = validacoes_exportadas[indice] if validacoes_exportadas else None
                            quantidade_item = item.get("quantidade")
                            preco_unitario_item = item.get("preco_pedido")
                            # valores_totais_exportados já traz o valor calculado
                            # com a quantidade em UN (antes da conversão de
                            # embalagem) — ver o loop acima. Só recalcula aqui
                            # (quantidade_item * preco_unitario_item) quando não
                            # há essa lista (cadastro indisponível: "quantidade"
                            # nunca é convertida nesse caso, então dá na mesma).
                            valor_total_item = (
                                valores_totais_exportados[indice]
                                if valores_totais_exportados is not None
                                else (
                                    quantidade_item * preco_unitario_item
                                    if quantidade_item is not None and preco_unitario_item is not None
                                    else None
                                )
                            )
                            itens_pedido_historico.append({
                                "codigo_acrus": item.get("codigo_acrus", ""),
                                "codigo_produto": item.get("produto", ""),
                                "ean": (validacao_item.get("ean") if validacao_item else None) or "",
                                "descricao": (validacao_item.get("descricao") if validacao_item else None) or "",
                                "quantidade": quantidade_item,
                                "preco_unitario": preco_unitario_item,
                                "valor_total": valor_total_item,
                            })

                        linhas_critica_historico = (
                            calcular_linhas_critica(numero_pedido, itens, validacoes, manter_divergencia_preco)
                            if validacoes else []
                        )

                        produtos_db.registrar_pedido_processado(
                            numero_pedido,
                            cnpj_cliente,
                            pedido_extraido.get("razao_social", ""),
                            vendedor,
                            condicao_pagamento,
                            nome,
                            itens_pedido=itens_pedido_historico,
                            itens_critica=linhas_critica_historico,
                        )
                    except Exception as e:
                        # Histórico é só para os relatórios em /relatorios — uma
                        # falha aqui nunca pode impedir o usuário de baixar o
                        # Pedido/Crítica, que já são a entrega principal.
                        logger.warning("Falha ao gravar histórico do pedido %s (não bloqueia o processamento): %s", numero_pedido, e)

                    logger.info(
                        "Pedido processado com sucesso: %s (arquivo %s) -> cnpj=%s itens=%d",
                        numero_pedido, nome, cnpj_cliente, len(itens_exportados),
                    )
                except Exception as e:
                    logger.error("Falha ao processar pedido %s (arquivo %s): %s", numero_pedido, nome, e)
                    erros.append((nome, f"Pedido {numero_pedido}: {e}"))

        if juntar_pedidos_em_um_arquivo and itens_combinados:
            raiz_cnpj = _raiz_cnpj(cnpj_para_arquivo_combinado)
            nome_combinado = f"Pedido_{raiz_cnpj}_combinado.xlsx"
            contador = 1
            while nome_combinado in nomes_arquivos:
                nome_combinado = f"Pedido_{raiz_cnpj}_combinado_{contador}.xlsx"
                contador += 1
            nomes_arquivos.add(nome_combinado)

            buffer = criar_planilha_pedido(
                itens_combinados,
                validacoes=validacoes_combinadas,
                mantidos_por_divergencia=mantidos_combinados,
                ajustados_por_estoque=ajustados_combinados,
            )
            arquivos_saida.append((nome_combinado, buffer))
            logger.info(
                "Pedido combinado gerado: %s (%d pedido(s), %d item(ns) no total).",
                nome_combinado, len({item["numero_pedido"] for item in itens_combinados}), len(itens_combinados),
            )

        if not arquivos_saida:
            logger.error("Requisição concluída sem nenhum arquivo processado (%d erro(s)).", len(erros))
            mensagens = "\n".join(f"- {nome}: {motivo}" for nome, motivo in erros)
            _finalizar_job(
                job_id,
                erro=f"Nenhum arquivo pôde ser processado.\n{mensagens}",
                erro_status=400,
            )
            return

        logger.info(
            "Requisição concluída: %d arquivo(s) gerado(s), %d erro(s), %d aviso(s) "
            "(pedido sem item aprovado), %d item(ns) no total.",
            len(arquivos_saida), len(erros), len(avisos), total_itens,
        )

        if len(arquivos_saida) == 1 and not erros:
            nome_arquivo, buffer = arquivos_saida[0]
            buffer.seek(0)
            _finalizar_job(
                job_id,
                resultado=buffer.read(),
                nome_arquivo=nome_arquivo,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            return

        zip_buffer = BytesIO()
        with zipfile.ZipFile(zip_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zip_file:
            for nome_arquivo, buffer in arquivos_saida:
                buffer.seek(0)
                zip_file.writestr(nome_arquivo, buffer.read())

            if erros:
                relatorio = "\n".join(f"{nome}: {motivo}" for nome, motivo in erros)
                zip_file.writestr("erros.txt", relatorio)

            if avisos:
                relatorio_avisos = "\n".join(
                    f"Pedido {numero_pedido} (CNPJ {cnpj_cliente}, arquivo {nome}): "
                    f"todos os itens foram para Crítica — nenhum Pedido gerado. Veja {nome_falta}."
                    for nome, numero_pedido, cnpj_cliente, nome_falta in avisos
                )
                zip_file.writestr("avisos.txt", relatorio_avisos)

        zip_buffer.seek(0)
        _finalizar_job(
            job_id,
            resultado=zip_buffer.read(),
            nome_arquivo="pedidos_exportados.zip",
            mimetype="application/zip",
        )
    except Exception as e:
        logger.error("Falha inesperada no job de processamento %s: %s", job_id, e)
        _finalizar_job(job_id, erro=f"Erro inesperado ao processar os arquivos: {e}", erro_status=500)


@app.get("/processar-status/<job_id>")
def processar_status(job_id):
    with _JOBS_LOCK:
        job = _JOBS.get(job_id)
        if job is None:
            return {"ok": False, "mensagem": "Job de processamento não encontrado."}, 404

        return {
            "ok": True,
            "processados": job["processados"],
            "total": job["total"],
            "concluido": job["concluido"],
        }


@app.get("/processar-resultado/<job_id>")
def processar_resultado(job_id):
    with _JOBS_LOCK:
        job = _JOBS.get(job_id)
        if job is None:
            return {"ok": False, "mensagem": "Job de processamento não encontrado."}, 404

        if not job["concluido"]:
            return {"ok": False, "mensagem": "Processamento ainda em andamento."}, 409

        if job["erro"]:
            erro, erro_status = job["erro"], job["erro_status"] or 400
            del _JOBS[job_id]
            return erro, erro_status

        resultado, nome_arquivo, mimetype = job["resultado"], job["nome_arquivo"], job["mimetype"]
        del _JOBS[job_id]

    return send_file(
        BytesIO(resultado),
        as_attachment=True,
        download_name=nome_arquivo,
        mimetype=mimetype,
    )


if __name__ == "__main__":
    # Necessário no Windows com PyInstaller: sem isso, cada processo
    # worker do ProcessPoolExecutor (ver _executar_processamento_pedidos)
    # tentaria reexecutar o próprio executável como se fosse a aplicação
    # principal, em vez de só rodar a tarefa que lhe foi passada.
    multiprocessing.freeze_support()

    try:
        produtos_db.fazer_backup_diario()
    except Exception as e:
        logger.warning("Falha ao gerar backup diário do produtos.db (não bloqueia a inicialização): %s", e)

    # Checagem de versão nova (ver _ESTADO_ATUALIZACAO/GET
    # /api/atualizacao-disponivel) — em thread solta pra nunca atrasar a
    # inicialização do app por causa de internet lenta/fora do ar.
    threading.Thread(target=_checar_atualizacao_em_segundo_plano, daemon=True).start()

    # No executável empacotado (PyInstaller) desativamos debug/reloader:
    # é um risco de segurança expor o debugger do Werkzeug em produção,
    # e o reloader (que reinicia o processo via subprocess) não é necessário
    # fora do desenvolvimento local.
    modo_debug = not getattr(sys, "frozen", False)
    app.run(debug=modo_debug, host="0.0.0.0", port=5000, threaded=True)
