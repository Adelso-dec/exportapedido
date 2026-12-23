from io import BytesIO
import json
from pathlib import Path
import threading
import time
import zipfile

import pytest
from openpyxl import Workbook, load_workbook

import web_app
import produtos_db

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"


def _cliente():
    return web_app.app.test_client()


TIMEOUT_JOB_TESTE = 60  # segundos — extrair .msg real (ex.: extract_msg) é lento;


def _esperar_job_concluir(client, job_id, timeout=TIMEOUT_JOB_TESTE):
    limite = time.monotonic() + timeout
    while time.monotonic() < limite:
        status = client.get(f"/processar-status/{job_id}").get_json()
        if status["concluido"]:
            return status
        time.sleep(0.05)
    raise TimeoutError(f"Job {job_id} não concluiu em {timeout}s no teste.")


def _processar(client, data):
    """POST em /processar e, se o processamento foi aceito (202 + job_id),
    espera o job em background concluir e devolve a resposta final de
    /processar-resultado — equivalente, para quem chama, à resposta
    síncrona que /processar devolvia antes de /processar ficar assíncrono
    (ver index.html/web_app.py: contador real de progresso "x/total").
    Erros de validação recusados antes de criar o job (400/409) já voltam
    direto no POST, sem job — devolvidos como estão.
    """
    resposta = client.post("/processar", data=data, content_type="multipart/form-data")
    if resposta.status_code != 202:
        return resposta

    job_id = resposta.get_json()["job_id"]
    _esperar_job_concluir(client, job_id)

    return client.get(f"/processar-resultado/{job_id}")


def _xlsx_produtos(criado_em):
    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    ws.append(["9999999999999", "0502-ME0999", "PRODUTO TESTE", "FAB", "TABELA A", "CX", 1, 1.0, 5, True, "DEP"])
    wb.properties.created = criado_em
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def test_processar_recusa_quando_cadastro_nunca_importado(db_temporario):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {"arquivos": (f, "pedido_exemplo_1.msg")})

    assert resp.status_code == 409
    assert "desatualizado" in resp.get_data(as_text=True) or "nunca foi importado" in resp.get_data(as_text=True)


def test_processar_recusa_quando_cadastro_desatualizado(db_com_dados, monkeypatch):
    monkeypatch.setattr(produtos_db, "LIMITE_HORAS_CADASTRO_PRODUTOS", -1)

    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {"arquivos": (f, "pedido_exemplo_1.msg")})

    assert resp.status_code == 409


def test_processar_funciona_com_cadastro_atualizado(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resp.status_code == 200


def test_processar_funciona_mesmo_se_gravar_historico_falhar(db_com_dados, monkeypatch):
    # O histórico (/relatorios) é só um efeito colateral do processamento
    # — uma falha ao gravar nunca pode impedir o usuário de baixar o
    # Pedido/Crítica, que já são a entrega principal (ver try/except
    # dedicado dentro de _executar_processamento_pedidos).
    def _levantar_erro(*args, **kwargs):
        raise RuntimeError("falha simulada ao gravar histórico")

    monkeypatch.setattr(produtos_db, "registrar_pedido_processado", _levantar_erro)

    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resp.status_code == 200


def test_processar_grava_historico_com_razao_social(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resp.status_code == 200

    pedidos = produtos_db.relatorio_pedidos()
    assert len(pedidos) == 1
    assert pedidos[0]["numero_pedido"] == "8595308"
    assert pedidos[0]["razao_social"] == "DISTRIBUICAO DE ALIMENTOS VANGUARDA S/A - V22-HOMERO"


def test_processar_recusa_quando_vendedor_ausente(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {"arquivos": (f, "pedido_exemplo_1.msg"), "condicao_pagamento": "001"})

    assert resp.status_code == 400
    assert "Vendedor" in resp.get_data(as_text=True)


def test_processar_recusa_quando_condicao_pagamento_ausente(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {"arquivos": (f, "pedido_exemplo_1.msg"), "vendedor": "1025"})

    assert resp.status_code == 400
    assert "Condição de pagamento" in resp.get_data(as_text=True)


def test_processar_grava_vendedor_e_condicao_selecionados(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001 - 28 dias",
        })

    assert resp.status_code == 200
    wb = load_workbook(BytesIO(resp.data))
    linhas = list(wb.active.iter_rows(min_row=2, values_only=True))
    assert linhas
    for linha in linhas:
        assert linha[1] == "1025"  # Coluna B — Vendedor
        assert linha[4] == "001 - 28 dias"  # Coluna E — Condição de Pagamento


def test_processar_condicao_por_pedido_quando_checkbox_desmarcado(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "aplicar_condicao_para_todos": "false",
            "condicoes_por_pedido": json.dumps({"8595308": "002 - 30 dias"}),
        })

    assert resp.status_code == 200
    wb = load_workbook(BytesIO(resp.data))
    linha = next(wb.active.iter_rows(min_row=2, values_only=True))
    assert linha[4] == "002 - 30 dias"


def test_processar_recusa_quando_pedido_sem_condicao_individual(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "aplicar_condicao_para_todos": "false",
            "condicoes_por_pedido": json.dumps({"outro_pedido": "002"}),
        })

    assert resp.status_code == 400
    assert "8595308" in resp.get_data(as_text=True)


def test_index_mostra_alerta_quando_desatualizado(db_temporario):
    client = _cliente()
    resp = client.get("/")
    assert resp.status_code == 200
    assert '<div class="alerta-cadastro">' in resp.get_data(as_text=True)


def test_index_sem_alerta_quando_atualizado(db_com_dados):
    client = _cliente()
    resp = client.get("/")
    assert resp.status_code == 200
    assert '<div class="alerta-cadastro">' not in resp.get_data(as_text=True)


def test_api_cadastro_status_desatualizado(db_temporario):
    # Usado pelo polling em _header.html pra recarregar a tela de Exportar
    # pedidos sozinha assim que o cadastro ficar fresco de novo.
    resp = _cliente().get("/api/cadastro-status")
    assert resp.status_code == 200
    assert resp.get_json() == {"desatualizado": True}


def test_api_cadastro_status_atualizado(db_com_dados):
    resp = _cliente().get("/api/cadastro-status")
    assert resp.status_code == 200
    assert resp.get_json() == {"desatualizado": False}


# ------------------------------------------------------------
# /api/atualizacao-disponivel
# ------------------------------------------------------------
def test_api_atualizacao_disponivel_sem_versao_conhecida(db_temporario, monkeypatch):
    monkeypatch.setitem(web_app._ESTADO_ATUALIZACAO, "versao_mais_recente", None)

    resp = _cliente().get("/api/atualizacao-disponivel")
    assert resp.get_json() == {
        "disponivel": False, "versaoAtual": web_app.VERSAO_APP, "versaoNova": None, "urlDownload": None,
    }


def test_api_atualizacao_disponivel_mesma_versao_nao_avisa(db_temporario, monkeypatch):
    monkeypatch.setitem(web_app._ESTADO_ATUALIZACAO, "versao_mais_recente", web_app.VERSAO_APP)

    resp = _cliente().get("/api/atualizacao-disponivel")
    assert resp.get_json()["disponivel"] is False


def test_api_atualizacao_disponivel_versao_mais_nova(db_temporario, monkeypatch):
    import atualizacao_cliente

    monkeypatch.setitem(web_app._ESTADO_ATUALIZACAO, "versao_mais_recente", "99.0.0")

    resp = _cliente().get("/api/atualizacao-disponivel")
    dados = resp.get_json()
    assert dados["disponivel"] is True
    assert dados["versaoNova"] == "99.0.0"
    assert dados["versaoAtual"] == web_app.VERSAO_APP
    assert dados["urlDownload"] == atualizacao_cliente.url_download()


# ------------------------------------------------------------
# Formato de "última importação" (agora mesmo / minutos / horas)
# ------------------------------------------------------------
def test_cadastro_mostra_agora_mesmo_logo_apos_importar(db_com_dados):
    resp = _cliente().get("/atualizacoes")
    assert "agora mesmo" in resp.get_data(as_text=True)


def test_cadastro_mostra_minutos_quando_menos_de_uma_hora(db_com_dados):
    from datetime import datetime, timedelta

    ha_45_min = (datetime.now(produtos_db.FUSO_HORARIO_LOCAL) - timedelta(minutes=45)).isoformat()
    with produtos_db._conectar() as conn:
        conn.execute(
            "UPDATE metadados_importacao SET atualizado_em = ? WHERE tipo = 'produtos'",
            (ha_45_min,),
        )
        conn.commit()

    texto = _cliente().get("/atualizacoes").get_data(as_text=True)
    assert "45 minutos" in texto
    assert "45.0h" not in texto


def test_cadastro_mostra_horas_quando_uma_hora_ou_mais(db_com_dados):
    from datetime import datetime, timedelta

    ha_5_horas = (datetime.now(produtos_db.FUSO_HORARIO_LOCAL) - timedelta(hours=5)).isoformat()
    with produtos_db._conectar() as conn:
        conn.execute(
            "UPDATE metadados_importacao SET atualizado_em = ? WHERE tipo = 'produtos'",
            (ha_5_horas,),
        )
        conn.commit()

    texto = _cliente().get("/atualizacoes").get_data(as_text=True)
    assert "5.0h" in texto


# ------------------------------------------------------------
# Regra de negócio: divergência de preço (Preço Un. do pedido < preço de tabela)
# ------------------------------------------------------------
def _xlsx_produtos_ME0006867(preco_unitario, ativo=True, estoque=100):
    """Cadastro com o produto real do fixture pedido_exemplo_1.msg
    (0502-ME0006867, cujo "Preço Un." no e-mail é 14,98 — ver
    tests/fixtures/pedido_exemplo_1.msg).
    """
    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    ws.append([
        "78922693", "0502-ME0006867", "PRODUTO TESTE DIVERGENCIA", "FAB", "TABELA A",
        "CX", 1, preco_unitario, estoque, ativo, "DEP",
    ])
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def _importar_produtos_teste(client, preco_unitario, ativo=True, estoque=100):
    resposta = client.post(
        "/cadastro/produtos",
        data={"arquivo": (_xlsx_produtos_ME0006867(preco_unitario, ativo, estoque), "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert resposta.get_json()["ok"] is True


def test_processar_remove_item_com_preco_de_tabela_maior_e_gera_falta(db_temporario):
    client = _cliente()
    # Preço de tabela (20.0) maior que o Preço Un. do e-mail (14.98) -> divergência.
    # Ativo e com estoque de sobra, pra isolar só a regra de preço.
    _importar_produtos_teste(client, preco_unitario=20.0, ativo=True, estoque=100)

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()
        nome_pedido = next(n for n in nomes if n.startswith("Pedido_"))
        nome_falta = next(n for n in nomes if n.startswith("Critica_"))

        wb_pedido = load_workbook(BytesIO(zip_arquivo.read(nome_pedido)))
        produtos_no_pedido = [row[5].value for row in wb_pedido.active.iter_rows(min_row=2)]
        assert "0502-ME0006867" not in produtos_no_pedido

        wb_falta = load_workbook(BytesIO(zip_arquivo.read(nome_falta)))
        linha_falta = [cell.value for cell in wb_falta.active[2]]
        assert linha_falta[2] == "21996"  # Cód. Acrus
        assert linha_falta[4] == "0502-ME0006867"  # Código do Produto
        assert linha_falta[13] == "Divergência de preço - Preço de tabela, maior que o preço do cliente"


def test_processar_mantem_item_quando_preco_de_tabela_nao_e_maior(db_temporario):
    client = _cliente()
    # Preço de tabela (10.0) menor que o Preço Un. do e-mail (14.98) -> sem divergência.
    _importar_produtos_teste(client, preco_unitario=10.0, ativo=True, estoque=100)

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resposta.status_code == 200
    # Sem faltas e um único arquivo processado -> baixa o .xlsx direto, sem zip.
    assert resposta.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    wb_pedido = load_workbook(BytesIO(resposta.data))
    produtos_no_pedido = [row[5].value for row in wb_pedido.active.iter_rows(min_row=2)]
    assert "0502-ME0006867" in produtos_no_pedido


def test_processar_mantem_divergencia_preco_quando_solicitado(db_temporario):
    client = _cliente()
    # Mesmo cenário de divergência do teste acima (preço de tabela 20.0 >
    # preço do e-mail 14.98), mas agora com manter_divergencia_preco=true:
    # o item deve continuar no Pedido (pintado amarelo) E também aparecer
    # na Falta (pintado amarelo), em vez de ser cortado.
    _importar_produtos_teste(client, preco_unitario=20.0, ativo=True, estoque=100)

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
            "manter_divergencia_preco": "true",
        })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()
        nome_pedido = next(n for n in nomes if n.startswith("Pedido_"))
        nome_falta = next(n for n in nomes if n.startswith("Critica_"))

        wb_pedido = load_workbook(BytesIO(zip_arquivo.read(nome_pedido)))
        ws_pedido = wb_pedido.active
        linhas_pedido = {row[5].value: row for row in ws_pedido.iter_rows(min_row=2)}
        assert "0502-ME0006867" in linhas_pedido
        linha_pedido = linhas_pedido["0502-ME0006867"]
        assert all(celula.fill.fgColor.rgb == "FFFFF200" for celula in linha_pedido)

        wb_falta = load_workbook(BytesIO(zip_arquivo.read(nome_falta)))
        ws_falta = wb_falta.active
        linha_falta_valores = [cell.value for cell in ws_falta[2]]
        assert linha_falta_valores[4] == "0502-ME0006867"
        assert linha_falta_valores[13] == "Divergência de preço - Preço de tabela, maior que o preço do cliente"
        assert all(celula.fill.fgColor.rgb == "FFFFF200" for celula in ws_falta[2])


# ------------------------------------------------------------
# Regra de negócio: conversão de Emb/Quantidade quando o produto não vende
# em UN (ver pedido_parser.escolher_embalagem_exportacao).
# ------------------------------------------------------------
def test_processar_converte_emb_e_quantidade_quando_produto_nao_vende_em_un(db_temporario):
    client = _cliente()
    # Item 0 de pedido_exemplo_1.msg (0502-ME0006867) pede quantidade=8 (ver
    # test_extrair_itens_pedido_exemplo_1). Sem "UN" cadastrada, só "CX"=4
    # (divide exato) -> deve exportar Emb=CX, Quantidade=2.
    _importar_produtos_teste(client, preco_unitario=10.0, ativo=True, estoque=100)
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0006867", "tipo_embalagem": "CX", "fator_conversao": 4}]
    )

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resposta.status_code == 200
    # Sem faltas (preço ok, estoque de sobra, embalagem fecha exata) -> xlsx direto.
    assert resposta.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    wb_pedido = load_workbook(BytesIO(resposta.data))
    linhas_pedido = {row[5].value: row for row in wb_pedido.active.iter_rows(min_row=2)}
    linha = linhas_pedido["0502-ME0006867"]
    assert linha[6].value == "CX"
    assert linha[7].value == 2


def test_processar_conversao_embalagem_nao_subestima_valor_no_historico(db_temporario):
    # Regressão: a "Quantidade" exportada vira 2 CX (ver teste acima), mas
    # "preco_pedido" (14.98) é sempre por UN -- o valor gravado no histórico
    # (itens_historico/pedidos_historico, usado por /relatorios) tem que
    # usar a quantidade original em UN (8), não a convertida (2), senão o
    # valor fica subestimado em 4x (o fator de conversão da caixa).
    client = _cliente()
    _importar_produtos_teste(client, preco_unitario=10.0, ativo=True, estoque=100)
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0006867", "tipo_embalagem": "CX", "fator_conversao": 4}]
    )

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    produtos = produtos_db.relatorio_produtos({"produto": "0502-ME0006867"})
    assert len(produtos) == 1
    assert produtos[0]["valor_total"] == pytest.approx(8 * 14.98)  # 8 UN, não 2 CX


def test_processar_embalagem_minima_nao_fechada_vira_falta(db_temporario):
    client = _cliente()
    # Quantidade pedida (8) menor que a única embalagem cadastrada (CT=20,
    # sem UN) -> não dá pra fechar nem uma unidade de embalagem, vira falta
    # (ver escolher_embalagem_exportacao) em vez de ir pro Pedido.
    _importar_produtos_teste(client, preco_unitario=10.0, ativo=True, estoque=100)
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0006867", "tipo_embalagem": "CT", "fator_conversao": 20}]
    )

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()
        nome_pedido = next(n for n in nomes if n.startswith("Pedido_"))
        nome_falta = next(n for n in nomes if n.startswith("Critica_"))

        wb_pedido = load_workbook(BytesIO(zip_arquivo.read(nome_pedido)))
        produtos_no_pedido = [row[5].value for row in wb_pedido.active.iter_rows(min_row=2)]
        assert "0502-ME0006867" not in produtos_no_pedido

        wb_falta = load_workbook(BytesIO(zip_arquivo.read(nome_falta)))
        linha_falta = [cell.value for cell in wb_falta.active[2]]
        assert linha_falta[4] == "0502-ME0006867"
        assert linha_falta[8] == 8  # Quantidade em Falta: original, não convertida.
        assert linha_falta[13] == "Estoque insuficiente para fechar embalagem mínima (CT=20)"


def test_processar_estoque_parcial_exporta_quantidade_ajustada_e_registra_critica(db_temporario):
    # pedido_exemplo_1.msg pede quantidade=8 do produto 0502-ME0006867.
    # Estoque parcial (5) -> exporta floor(5 * 1.0) = 5 no Pedido, e a
    # Crítica registra a quantidade ORIGINAL (8) com o motivo do ajuste.
    client = _cliente()
    _importar_produtos_teste(client, preco_unitario=10.0, ativo=True, estoque=5)

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()
        nome_pedido = next(n for n in nomes if n.startswith("Pedido_"))
        nome_falta = next(n for n in nomes if n.startswith("Critica_"))

        wb_pedido = load_workbook(BytesIO(zip_arquivo.read(nome_pedido)))
        linhas_pedido = {row[5].value: row for row in wb_pedido.active.iter_rows(min_row=2)}
        linha_pedido = linhas_pedido["0502-ME0006867"]
        assert linha_pedido[7].value == 5
        assert linha_pedido[0].fill.fgColor.rgb == "FF92CDDC"

        wb_falta = load_workbook(BytesIO(zip_arquivo.read(nome_falta)))
        linha_falta = [cell.value for cell in wb_falta.active[2]]
        assert linha_falta[4] == "0502-ME0006867"
        assert linha_falta[6] == 8  # Quantidade Pedida
        assert linha_falta[7] == 5  # Quantidade Atendida
        assert linha_falta[8] == 3  # Quantidade em Falta (8 - 5)
        assert linha_falta[13] == (
            "Estoque insuficiente - exportado 5 de 8 solicitado(s) (100% do estoque disponível)"
        )
        assert wb_falta.active.cell(row=2, column=1).fill.fgColor.rgb == "FF92CDDC"


def test_processar_dois_pedidos_mesmo_produto_descontam_estoque_do_lote(db_temporario):
    # Regressão: dois pedidos do MESMO lote pedindo o mesmo produto não
    # podem ser avaliados cada um contra o estoque "cheio" do cadastro,
    # senão os dois prometem o mesmo estoque. Estoque=10, cada pedido pede
    # 8 (quantidade fixa de _montar_eml_pedido, ver extrair_itens_do_email:
    # emb=4 x qtde=2): o 1º cabe inteiro (8<=10, sem crítica nenhuma) e
    # consome 8, sobrando 2 pro 2º — que aí SIM vira "Estoque insuficiente"
    # e exporta floor(2 * 1.0) = 2, não floor(10 * 1.0) = 10 (o que
    # aconteceria se o 2º pedido ainda visse o estoque cheio).
    client = _cliente()
    _importar_produtos_teste(client, preco_unitario=10.0, ativo=True, estoque=10)

    resposta = _processar(client, {
        "arquivos": [
            (BytesIO(_montar_eml_pedido("111111", "ME0006867")), "pedido1.eml"),
            (BytesIO(_montar_eml_pedido("222222", "ME0006867")), "pedido2.eml"),
        ],
        "vendedor": "1025",
        "aplicar_condicao_para_todos": "true",
        "condicao_pagamento": "001",
    })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()

        # Pedido 1: sem crítica, exporta os 8 inteiros -- nenhuma Falta.
        nome_pedido1 = next(n for n in nomes if n.startswith("Pedido_") and "111111" in n)
        wb_pedido1 = load_workbook(BytesIO(zip_arquivo.read(nome_pedido1)))
        linha1 = {row[5].value: row for row in wb_pedido1.active.iter_rows(min_row=2)}["0502-ME0006867"]
        assert linha1[7].value == 8
        assert not any(n.startswith("Critica_") and "111111" in n for n in nomes)

        # Pedido 2: só sobrou 2 de estoque -- ajusta pra floor(2*1.0)=2,
        # não floor(10*1.0)=10 (o que aconteceria sem o saldo compartilhado).
        nome_pedido2 = next(n for n in nomes if n.startswith("Pedido_") and "222222" in n)
        wb_pedido2 = load_workbook(BytesIO(zip_arquivo.read(nome_pedido2)))
        linha2 = {row[5].value: row for row in wb_pedido2.active.iter_rows(min_row=2)}["0502-ME0006867"]
        assert linha2[7].value == 2

        nome_falta2 = next(n for n in nomes if n.startswith("Critica_") and "222222" in n)
        wb_falta2 = load_workbook(BytesIO(zip_arquivo.read(nome_falta2)))
        linha_falta2 = [cell.value for cell in wb_falta2.active[2]]
        assert linha_falta2[6] == 8  # Quantidade Pedida
        assert linha_falta2[7] == 2  # Quantidade Atendida (saldo do lote, não o estoque cheio)
        assert linha_falta2[13] == (
            "Estoque insuficiente - exportado 2 de 8 solicitado(s) (100% do estoque disponível)"
        )


def test_processar_embalagem_convertida_nao_corrompe_quantidade_original_na_falta(db_temporario):
    # Regressão do bug de "copy-on-write": quando o item é mantido no Pedido
    # por manter_divergencia_preco mas também aparece na Falta (pintado
    # amarelo), "Valor Total Pedido"/"Valor Total de Tabela" precisam
    # continuar usando a quantidade ORIGINAL (8, em UN), não a quantidade
    # já convertida pra embalagem (2, em CX) gravada no Pedido — a
    # "Quantidade em Falta" em si fica 0 (mantido_por_divergencia = 100%
    # entregue), mas o valor não some junto.
    # preco_unitario=80 normaliza pra 20 (80/4, fator da única embalagem
    # cadastrada — ver preco_unitario_normalizado), preservando a divergência
    # de preço (20 > 14.98) que esse teste depende de existir.
    client = _cliente()
    _importar_produtos_teste(client, preco_unitario=80.0, ativo=True, estoque=100)
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0006867", "tipo_embalagem": "CX", "fator_conversao": 4}]
    )

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
            "manter_divergencia_preco": "true",
        })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()
        nome_pedido = next(n for n in nomes if n.startswith("Pedido_"))
        nome_falta = next(n for n in nomes if n.startswith("Critica_"))

        wb_pedido = load_workbook(BytesIO(zip_arquivo.read(nome_pedido)))
        linhas_pedido = {row[5].value: row for row in wb_pedido.active.iter_rows(min_row=2)}
        linha_pedido = linhas_pedido["0502-ME0006867"]
        assert linha_pedido[6].value == "CX"
        assert linha_pedido[7].value == 2

        wb_falta = load_workbook(BytesIO(zip_arquivo.read(nome_falta)))
        linha_falta = [cell.value for cell in wb_falta.active[2]]
        assert linha_falta[4] == "0502-ME0006867"
        assert linha_falta[8] == 0  # Quantidade em Falta: mantido_por_divergencia = 0 (100% entregue).
        assert linha_falta[9] == 14.98  # Preço do Pedido
        assert linha_falta[10] == pytest.approx(8 * 14.98)  # Valor Total Pedido
        assert linha_falta[11] == 20.0  # Preço de Tabela
        assert linha_falta[12] == pytest.approx(8 * 20.0)  # Valor Total de Tabela


# ------------------------------------------------------------
# /config e /atualizacoes
# ------------------------------------------------------------
def test_config_pagina_abre(db_temporario):
    resp = _cliente().get("/config")
    assert resp.status_code == 200


def test_atualizacoes_pagina_abre(db_temporario):
    resp = _cliente().get("/atualizacoes")
    assert resp.status_code == 200


# ------------------------------------------------------------
# /cadastro/embalagens e /api/embalagens/* (correção manual de anomalias)
# ------------------------------------------------------------
def test_cadastro_embalagens_pagina_abre(db_temporario):
    resp = _cliente().get("/cadastro/embalagens")
    assert resp.status_code == 200


def test_api_buscar_embalagens_produto_nao_encontrado(db_temporario):
    resp = _cliente().get("/api/embalagens/0502-INEXISTENTE")
    dados = resp.get_json()

    assert dados["encontrado"] is False
    assert dados["nome_produto"] is None
    assert dados["embalagens"] == []


def test_api_buscar_embalagens_traz_sincronizado_e_corrigido(db_com_dados):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )

    resp = _cliente().get("/api/embalagens/0502-ME0001")
    dados = resp.get_json()

    assert dados["encontrado"] is True
    assert dados["embalagens"] == [
        {"tipo_embalagem": "DZ", "fator_sincronizado": 1.0, "fator_corrigido": None, "fator_efetivo": 1.0}
    ]


def test_api_buscar_embalagens_por_ean(db_com_dados):
    # Produto 0502-ME0001 tem EAN "1111111111111" (produtos_amostra.xlsx).
    resp = _cliente().get("/api/embalagens/1111111111111")
    dados = resp.get_json()

    assert dados["encontrado"] is True
    assert dados["id_externo"] == "0502-ME0001"


def test_api_salvar_correcao_embalagem(db_com_dados):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    client = _cliente()

    resp = client.post(
        "/api/embalagens/correcao",
        json={"id_externo": "0502-ME0001", "tipo_embalagem": "dz", "fator_conversao": 12},
    )
    dados = resp.get_json()

    assert resp.status_code == 200
    assert dados["ok"] is True
    assert dados["produto"]["embalagens"] == [
        {"tipo_embalagem": "DZ", "fator_sincronizado": 1.0, "fator_corrigido": 12.0, "fator_efetivo": 12.0}
    ]
    # Reflete imediatamente no cadastro usado pela geração de pedidos.
    assert produtos_db.listar_embalagens("0502-ME0001") == [{"tipo_embalagem": "DZ", "fator_conversao": 12.0}]


def test_api_salvar_correcao_embalagem_rejeita_fator_invalido(db_com_dados):
    resp = _cliente().post(
        "/api/embalagens/correcao",
        json={"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": -1},
    )
    dados = resp.get_json()

    assert resp.status_code == 400
    assert dados["ok"] is False


def test_api_salvar_correcao_embalagem_rejeita_sem_tipo(db_com_dados):
    resp = _cliente().post(
        "/api/embalagens/correcao",
        json={"id_externo": "0502-ME0001", "tipo_embalagem": "", "fator_conversao": 12},
    )
    assert resp.status_code == 400


def test_api_remover_correcao_embalagem(db_com_dados):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    produtos_db.salvar_correcao_embalagem("0502-ME0001", "DZ", 12)
    client = _cliente()

    resp = client.post(
        "/api/embalagens/correcao/remover",
        json={"id_externo": "0502-ME0001", "tipo_embalagem": "DZ"},
    )
    dados = resp.get_json()

    assert resp.status_code == 200
    assert dados["ok"] is True
    assert produtos_db.listar_embalagens("0502-ME0001") == [{"tipo_embalagem": "DZ", "fator_conversao": 1.0}]


def test_api_remover_correcao_embalagem_sem_parametros(db_com_dados):
    resp = _cliente().post("/api/embalagens/correcao/remover", json={"id_externo": "0502-ME0001"})
    assert resp.status_code == 400


def _configurar_servidor_correcoes():
    import app_config
    app_config.definir_configuracao_servidor_correcoes("https://exemplo.onrender.com", "token-123", "Adelso")


def test_api_salvar_correcao_embalagem_publica_no_servidor_central_quando_configurado(db_com_dados, monkeypatch):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    _configurar_servidor_correcoes()

    chamadas = []
    concluido = threading.Event()

    def _fake(id_externo, tipo_embalagem, fator_conversao):
        chamadas.append((id_externo, tipo_embalagem, fator_conversao))
        concluido.set()

    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "salvar_correcao_embalagem_remoto", _fake)

    resp = _cliente().post(
        "/api/embalagens/correcao",
        json={"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12},
    )

    assert resp.status_code == 200
    # a gravação local já respondeu; a publicação central roda numa thread
    # solta em segundo plano (ver _publicar_em_segundo_plano) — espera ela
    # terminar antes de checar que foi chamada.
    assert concluido.wait(timeout=2)
    assert chamadas == [("0502-ME0001", "DZ", 12)]
    assert produtos_db.listar_embalagens("0502-ME0001") == [{"tipo_embalagem": "DZ", "fator_conversao": 12.0}]


def test_api_salvar_correcao_embalagem_falha_no_servidor_central_nao_bloqueia_gravacao_local(db_com_dados, monkeypatch, caplog):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    _configurar_servidor_correcoes()

    concluido = threading.Event()

    def _falha(*args, **kwargs):
        concluido.set()
        raise ValueError("Não foi possível conectar ao servidor de correções: falhou.")

    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "salvar_correcao_embalagem_remoto", _falha)

    resp = _cliente().post(
        "/api/embalagens/correcao",
        json={"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12},
    )

    # a publicação central é assíncrona (ver _publicar_em_segundo_plano): o
    # usuário não espera por ela, e uma falha lá não impede a gravação local
    # (diferente do comportamento antigo, síncrono, onde isso bloqueava).
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert produtos_db.listar_embalagens("0502-ME0001") == [{"tipo_embalagem": "DZ", "fator_conversao": 12.0}]
    assert concluido.wait(timeout=2)


def test_api_remover_correcao_embalagem_publica_no_servidor_central_quando_configurado(db_com_dados, monkeypatch):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    produtos_db.salvar_correcao_embalagem("0502-ME0001", "DZ", 12)
    _configurar_servidor_correcoes()

    chamadas = []
    concluido = threading.Event()

    def _fake(id_externo, tipo_embalagem):
        chamadas.append((id_externo, tipo_embalagem))
        concluido.set()

    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "remover_correcao_embalagem_remoto", _fake)

    resp = _cliente().post(
        "/api/embalagens/correcao/remover",
        json={"id_externo": "0502-ME0001", "tipo_embalagem": "DZ"},
    )

    assert resp.status_code == 200
    assert concluido.wait(timeout=2)
    assert chamadas == [("0502-ME0001", "DZ")]


# ------------------------------------------------------------
# /api/de-para-cliente
# ------------------------------------------------------------
def test_api_listar_de_para_cliente_vazio(db_temporario):
    resp = _cliente().get("/api/de-para-cliente")
    dados = resp.get_json()

    assert resp.status_code == 200
    assert dados["ok"] is True
    assert dados["linhas"] == []


def test_api_salvar_de_para_cliente(db_com_dados):
    client = _cliente()
    resp = client.post(
        "/api/de-para-cliente",
        json={"cnpj_cliente": "11.222.333/0001-81", "codigo_cliente": "45522", "id_externo": "0502-ME0001"},
    )
    dados = resp.get_json()

    assert resp.status_code == 200
    assert dados["ok"] is True
    assert len(dados["linhas"]) == 1
    assert dados["linhas"][0]["codigo_cliente"] == "45522"
    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") == "0502-ME0001"


def test_api_salvar_de_para_cliente_rejeita_sem_codigo(db_com_dados):
    resp = _cliente().post(
        "/api/de-para-cliente",
        json={"cnpj_cliente": "11.222.333/0001-81", "codigo_cliente": "", "id_externo": "0502-ME0001"},
    )
    dados = resp.get_json()

    assert resp.status_code == 400
    assert dados["ok"] is False


def test_api_remover_de_para_cliente(db_com_dados):
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0001")
    client = _cliente()

    resp = client.post(
        "/api/de-para-cliente/remover",
        json={"cnpj_cliente": "11.222.333/0001-81", "codigo_cliente": "45522"},
    )
    dados = resp.get_json()

    assert resp.status_code == 200
    assert dados["ok"] is True
    assert dados["linhas"] == []
    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") is None


def test_api_remover_de_para_cliente_sem_parametros(db_com_dados):
    resp = _cliente().post("/api/de-para-cliente/remover", json={"cnpj_cliente": "11.222.333/0001-81"})
    assert resp.status_code == 400


def test_api_salvar_de_para_cliente_publica_no_servidor_central_quando_configurado(db_com_dados, monkeypatch):
    _configurar_servidor_correcoes()

    chamadas = []
    concluido = threading.Event()

    def _fake(cnpj_cliente, codigo_cliente, id_externo):
        chamadas.append((cnpj_cliente, codigo_cliente, id_externo))
        concluido.set()

    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "salvar_de_para_cliente_remoto", _fake)

    resp = _cliente().post(
        "/api/de-para-cliente",
        json={"cnpj_cliente": "11.222.333/0001-81", "codigo_cliente": "45522", "id_externo": "0502-ME0001"},
    )

    assert resp.status_code == 200
    assert concluido.wait(timeout=2)
    assert chamadas == [("11.222.333/0001-81", "45522", "0502-ME0001")]
    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") == "0502-ME0001"


def test_api_salvar_de_para_cliente_falha_no_servidor_central_nao_bloqueia_gravacao_local(db_com_dados, monkeypatch):
    _configurar_servidor_correcoes()

    concluido = threading.Event()

    def _falha(*args, **kwargs):
        concluido.set()
        raise ValueError("Falha ao salvar o de/para no servidor central.")

    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "salvar_de_para_cliente_remoto", _falha)

    resp = _cliente().post(
        "/api/de-para-cliente",
        json={"cnpj_cliente": "11.222.333/0001-81", "codigo_cliente": "45522", "id_externo": "0502-ME0001"},
    )

    assert resp.status_code == 200
    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") == "0502-ME0001"
    assert concluido.wait(timeout=2)


def test_api_remover_de_para_cliente_publica_no_servidor_central_quando_configurado(db_com_dados, monkeypatch):
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0001")
    _configurar_servidor_correcoes()

    chamadas = []
    concluido = threading.Event()

    def _fake(cnpj_cliente, codigo_cliente):
        chamadas.append((cnpj_cliente, codigo_cliente))
        concluido.set()

    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "remover_de_para_cliente_remoto", _fake)

    resp = _cliente().post(
        "/api/de-para-cliente/remover",
        json={"cnpj_cliente": "11.222.333/0001-81", "codigo_cliente": "45522"},
    )

    assert resp.status_code == 200
    assert concluido.wait(timeout=2)
    assert chamadas == [("11.222.333/0001-81", "45522")]


# ------------------------------------------------------------
# /api/sincronizar-correcoes-centrais
# ------------------------------------------------------------
def test_api_sincronizar_correcoes_centrais(db_temporario, monkeypatch):
    monkeypatch.setattr(
        web_app.servidor_correcoes_cliente,
        "listar_correcoes_embalagem_remoto",
        lambda: [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12}],
    )
    monkeypatch.setattr(
        web_app.servidor_correcoes_cliente,
        "listar_de_para_cliente_remoto",
        lambda: [{"cnpj_cliente": "11222333000181", "codigo_cliente": "45522", "id_externo": "0502-ME0001"}],
    )

    resp = _cliente().post("/api/sincronizar-correcoes-centrais", json={})
    dados = resp.get_json()

    assert resp.status_code == 200
    assert dados["success"] is True
    assert dados["totalCorrecoesEmbalagem"] == 1
    assert dados["totalDePara"] == 1
    assert produtos_db.buscar_de_para_cliente("11222333000181", "45522") == "0502-ME0001"


def test_api_sincronizar_correcoes_centrais_erro_do_servidor_central(db_temporario, monkeypatch):
    def _falha():
        raise ValueError("Servidor de correções não configurado — vá em Configurações e preencha a URL e o token.")

    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "listar_correcoes_embalagem_remoto", _falha)

    resp = _cliente().post("/api/sincronizar-correcoes-centrais", json={})
    dados = resp.get_json()

    assert resp.status_code == 409
    assert dados["success"] is False
    assert dados["error"]["code"] == "RECONCILIACAO_ABORTADA"


def test_api_sincronizar_correcoes_centrais_guarda_aborta_e_forcar_ignora(db_temporario, monkeypatch):
    produtos_db.importar_correcoes_embalagem_remotas(
        [{"id_externo": f"0502-ME{i:04d}", "tipo_embalagem": "DZ", "fator_conversao": 1} for i in range(10)]
    )
    monkeypatch.setattr(
        web_app.servidor_correcoes_cliente,
        "listar_correcoes_embalagem_remoto",
        lambda: [{"id_externo": "0502-ME0000", "tipo_embalagem": "DZ", "fator_conversao": 1}],
    )
    monkeypatch.setattr(web_app.servidor_correcoes_cliente, "listar_de_para_cliente_remoto", lambda: [])

    client = _cliente()
    resp = client.post("/api/sincronizar-correcoes-centrais", json={})
    assert resp.status_code == 409
    assert resp.get_json()["error"]["code"] == "RECONCILIACAO_ABORTADA"

    resp_forcado = client.post("/api/sincronizar-correcoes-centrais", json={"forcar": True})
    dados = resp_forcado.get_json()
    assert resp_forcado.status_code == 200
    assert dados["success"] is True
    assert dados["totalCorrecoesEmbalagemRemovidas"] == 9


def test_processar_de_para_cliente_tem_prioridade_sobre_referencia_extraida(db_temporario):
    # Item 0 de pedido_exemplo_1.msg tem codigo_acrus "21996" (coluna
    # "Produto" do e-mail) e Ref extraída "0502-ME0006867". Cadastra essa
    # Ref como INATIVA (sozinha, iria pra Crítica) e um produto OUTRO,
    # ativo, com de/para pro código "21996" pro cliente desse pedido — o
    # de/para tem que vencer: o Pedido sai com o produto mapeado, não com
    # a Ref extraída do e-mail.
    client = _cliente()

    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    ws.append(["78922693", "0502-ME0006867", "PRODUTO INATIVO", "FAB", "TABELA A", "CX", 1, 14.98, 100, False, "DEP"])
    ws.append(["11112222", "0502-MEDEPARA", "PRODUTO DO DE/PARA", "FAB", "TABELA A", "CX", 1, 14.98, 100, True, "DEP"])
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    resposta_import = client.post(
        "/cadastro/produtos",
        data={"arquivo": (buffer, "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert resposta_import.get_json()["ok"] is True

    produtos_db.salvar_de_para_cliente("31838128002287", "21996", "0502-MEDEPARA")

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resposta.status_code == 200
    # Nenhum item vira falta (os "não encontrado" ficam no Pedido, pintados
    # de vermelho — não vão pra Crítica, ver avaliar_falta), então só o
    # Pedido é gerado — resposta é a planilha direto, sem zip (mesma regra
    # de "um único arquivo" já usada pra Crítica isolada).
    assert resposta.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    wb_pedido = load_workbook(BytesIO(resposta.data))
    produtos_no_pedido = [row[5].value for row in wb_pedido.active.iter_rows(min_row=2)]

    assert "0502-MEDEPARA" in produtos_no_pedido
    assert "0502-ME0006867" not in produtos_no_pedido


def test_correcao_embalagem_muda_o_resultado_exportado_no_processar(db_temporario):
    # Regressão do caso real que motivou essa tela: produto sem UN, só DZ
    # (sincronizado com fator errado = 1) e CX (fator = 4). Sem corrigir, a
    # conversão escolhe DZ (menor fator) e exporta Quantidade=8 (igual ao
    # pedido, só relabeled) — com a correção (DZ=12), CX passa a ter o
    # menor fator e a conversão muda para Emb=CX, Quantidade=2.
    client = _cliente()
    _importar_produtos_teste(client, preco_unitario=10.0, ativo=True, estoque=100)
    produtos_db.importar_embalagens_produtos(
        [
            {"id_externo": "0502-ME0006867", "tipo_embalagem": "DZ", "fator_conversao": 1},
            {"id_externo": "0502-ME0006867", "tipo_embalagem": "CX", "fator_conversao": 4},
        ]
    )

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta_antes = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })
    linha_antes = {
        row[5].value: row for row in load_workbook(BytesIO(resposta_antes.data)).active.iter_rows(min_row=2)
    }["0502-ME0006867"]
    assert linha_antes[6].value == "DZ"
    assert linha_antes[7].value == 8

    produtos_db.salvar_correcao_embalagem("0502-ME0006867", "DZ", 12)

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta_depois = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.msg"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })
    linha_depois = {
        row[5].value: row for row in load_workbook(BytesIO(resposta_depois.data)).active.iter_rows(min_row=2)
    }["0502-ME0006867"]
    assert linha_depois[6].value == "CX"
    assert linha_depois[7].value == 2


def test_cadastro_produtos_recusa_planilha_duplicada(db_temporario):
    from datetime import datetime

    client = _cliente()
    criado_em = datetime(2026, 1, 1, 10, 0, 0)

    r1 = client.post(
        "/cadastro/produtos",
        data={"arquivo": (_xlsx_produtos(criado_em), "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert r1.status_code == 200
    assert r1.get_json()["ok"] is True

    r2 = client.post(
        "/cadastro/produtos",
        data={"arquivo": (_xlsx_produtos(criado_em), "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert r2.status_code == 409
    assert r2.get_json()["ok"] is False
    assert "já foi importada" in r2.get_json()["mensagem"]


# ------------------------------------------------------------
# /identificar-pedidos e /api/vendedores, /api/condicoes-pagamento:
# filiais da mesma raiz de CNPJ no mesmo lote
# ------------------------------------------------------------
def _montar_eml_com_cnpj(cnpj_formatado: str, numero_pedido: str = "999999") -> bytes:
    """Monta um .eml mínimo com um único item, variando CNPJ e número do
    pedido — usado para testar o agrupamento por raiz de CNPJ.
    """
    html = f"""<html><body>
<p>Numero do Pedido: {numero_pedido}</p>
<p>CNPJ: {cnpj_formatado}</p>
<table><tr><td>ITENS DO PEDIDO</td></tr></table>
<table>
<tr><td>c0</td><td>21996</td><td>c2</td><td>UN</td><td>4</td><td>2</td><td>14,98</td><td>c7</td><td>c8</td><td>c9</td><td>c10</td><td>c11</td><td>c12</td></tr>
<tr><td>Ref:ME0005467</td></tr>
<tr><td>EAN: 78922693</td></tr>
</table>
</body></html>"""

    eml = (
        "From: teste@teste.com\r\n"
        "To: teste@teste.com\r\n"
        "Subject: teste\r\n"
        "MIME-Version: 1.0\r\n"
        "Content-Type: text/html; charset=utf-8\r\n"
        "\r\n" + html
    )
    return eml.encode("utf-8")


def test_identificar_pedidos_permite_filiais_da_mesma_raiz(db_temporario):
    # pedido_exemplo_1.msg (CNPJ 31838128002287) e pedido_exemplo_2.msg
    # (CNPJ 31838128000403) são filiais reais da mesma raiz (31838128) —
    # antes dessa mudança, esse lote era recusado por "clientes diferentes".
    client = _cliente()

    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f1, \
         open(FIXTURES_DIR / "pedido_exemplo_2.msg", "rb") as f2:
        resposta = client.post(
            "/identificar-pedidos",
            data={"arquivos": [(f1, "pedido_exemplo_1.msg"), (f2, "pedido_exemplo_2.msg")]},
            content_type="multipart/form-data",
        )

    corpo = resposta.get_json()
    assert resposta.status_code == 200
    assert corpo["ok"] is True
    assert sorted(corpo["cnpjs"]) == ["31838128000403", "31838128002287"]


def test_identificar_pedidos_recusa_empresas_diferentes(db_temporario):
    client = _cliente()

    arquivo_a = _montar_eml_com_cnpj("31.838.128/0022-87", numero_pedido="111111")
    arquivo_b = _montar_eml_com_cnpj("99.888.777/0001-10", numero_pedido="222222")

    resposta = client.post(
        "/identificar-pedidos",
        data={
            "arquivos": [
                (BytesIO(arquivo_a), "a.eml"),
                (BytesIO(arquivo_b), "b.eml"),
            ]
        },
        content_type="multipart/form-data",
    )

    corpo = resposta.get_json()
    assert resposta.status_code == 409
    assert corpo["ok"] is False
    assert "empresas diferentes" in corpo["mensagem"]


def test_identificar_pedidos_aceita_empresas_diferentes_quando_configuracao_habilitada(db_temporario):
    import app_config
    app_config.definir_permitir_multiplas_empresas_no_lote(True)

    client = _cliente()
    arquivo_a = _montar_eml_com_cnpj("31.838.128/0022-87", numero_pedido="111111")
    arquivo_b = _montar_eml_com_cnpj("99.888.777/0001-10", numero_pedido="222222")

    resposta = client.post(
        "/identificar-pedidos",
        data={
            "arquivos": [
                (BytesIO(arquivo_a), "a.eml"),
                (BytesIO(arquivo_b), "b.eml"),
            ]
        },
        content_type="multipart/form-data",
    )

    corpo = resposta.get_json()
    assert resposta.status_code == 200
    assert corpo["ok"] is True
    assert sorted(corpo["cnpjs"]) == ["31838128002287", "99888777000110"]


# ------------------------------------------------------------
# /api/configuracoes
# ------------------------------------------------------------
def test_api_obter_configuracoes_padrao_e_bloqueado(db_temporario):
    resposta = _cliente().get("/api/configuracoes")

    assert resposta.get_json() == {
        "permitirMultiplasEmpresas": False,
        "servidorCorrecoesTravado": False,
        "servidorCorrecoesUrl": "",
        "servidorCorrecoesToken": "",
        "servidorCorrecoesResponsavel": "",
    }


def test_api_definir_permitir_multiplas_empresas(db_temporario):
    client = _cliente()
    resposta = client.post("/api/configuracoes/permitir-multiplas-empresas", json={"valor": True})

    assert resposta.get_json() == {"ok": True, "permitirMultiplasEmpresas": True}
    assert client.get("/api/configuracoes").get_json() == {
        "permitirMultiplasEmpresas": True,
        "servidorCorrecoesTravado": False,
        "servidorCorrecoesUrl": "",
        "servidorCorrecoesToken": "",
        "servidorCorrecoesResponsavel": "",
    }


def test_api_definir_configuracao_servidor_correcoes_primeira_vez_exige_senha(db_temporario):
    resposta = _cliente().post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso"},
    )

    assert resposta.status_code == 400
    assert resposta.get_json()["ok"] is False


def test_api_definir_configuracao_servidor_correcoes_primeira_vez_trava(db_temporario):
    client = _cliente()
    resposta = client.post(
        "/api/configuracoes/servidor-correcoes",
        json={
            "url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso",
            "senha": "segredo123",
        },
    )

    assert resposta.get_json() == {"ok": True}

    # depois de salvar, a tela trava — GET não devolve mais os valores reais.
    config = client.get("/api/configuracoes").get_json()
    assert config["servidorCorrecoesTravado"] is True
    assert config["servidorCorrecoesUrl"] == ""
    assert config["servidorCorrecoesToken"] == ""
    assert config["servidorCorrecoesResponsavel"] == ""

    import app_config
    assert app_config.servidor_correcoes_url() == "https://exemplo.onrender.com"
    assert app_config.servidor_correcoes_token() == "abc123"


def test_api_definir_configuracao_servidor_correcoes_sem_senha_na_proxima_vez_falha(db_temporario):
    client = _cliente()
    client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso", "senha": "segredo123"},
    )

    resposta = client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://outro.onrender.com", "token": "xyz", "responsavel": "Outro"},
    )

    assert resposta.status_code == 401
    assert resposta.get_json()["ok"] is False

    import app_config
    # nada mudou — a tentativa sem senha correta não gravou.
    assert app_config.servidor_correcoes_url() == "https://exemplo.onrender.com"


def test_api_definir_configuracao_servidor_correcoes_com_senha_certa_atualiza(db_temporario):
    client = _cliente()
    client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso", "senha": "segredo123"},
    )

    resposta = client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://outro.onrender.com", "token": "xyz", "responsavel": "Outro", "senha": "segredo123"},
    )

    assert resposta.get_json() == {"ok": True}

    import app_config
    assert app_config.servidor_correcoes_url() == "https://outro.onrender.com"


def test_api_definir_configuracao_servidor_correcoes_troca_senha(db_temporario):
    client = _cliente()
    client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso", "senha": "velha"},
    )
    client.post(
        "/api/configuracoes/servidor-correcoes",
        json={
            "url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso",
            "senha": "velha", "nova_senha": "nova",
        },
    )

    # a senha antiga não serve mais.
    resposta_velha = client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso", "senha": "velha"},
    )
    assert resposta_velha.status_code == 401

    resposta_nova = client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso", "senha": "nova"},
    )
    assert resposta_nova.get_json() == {"ok": True}


def test_api_desbloquear_servidor_correcoes_sem_estar_travado(db_temporario):
    resposta = _cliente().post("/api/configuracoes/servidor-correcoes/desbloquear", json={"senha": "qualquer"})
    assert resposta.status_code == 400


def test_api_desbloquear_servidor_correcoes_senha_errada(db_temporario):
    client = _cliente()
    client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso", "senha": "certa"},
    )

    resposta = client.post("/api/configuracoes/servidor-correcoes/desbloquear", json={"senha": "errada"})
    assert resposta.status_code == 401
    assert resposta.get_json()["ok"] is False


def test_api_desbloquear_servidor_correcoes_senha_certa_devolve_valores(db_temporario):
    client = _cliente()
    client.post(
        "/api/configuracoes/servidor-correcoes",
        json={"url": "https://exemplo.onrender.com", "token": "abc123", "responsavel": "Adelso", "senha": "certa"},
    )

    resposta = client.post("/api/configuracoes/servidor-correcoes/desbloquear", json={"senha": "certa"})
    dados = resposta.get_json()

    assert resposta.status_code == 200
    assert dados == {
        "ok": True,
        "url": "https://exemplo.onrender.com",
        "token": "abc123",
        "responsavel": "Adelso",
    }


def test_identificar_pedidos_campo_cnpj_e_sempre_o_primeiro_da_lista_ordenada(db_temporario):
    client = _cliente()

    arquivo_a = _montar_eml_com_cnpj("31.838.128/0022-87", numero_pedido="111111")
    arquivo_b = _montar_eml_com_cnpj("31.838.128/0004-03", numero_pedido="222222")

    resposta = client.post(
        "/identificar-pedidos",
        data={
            "arquivos": [
                (BytesIO(arquivo_a), "a.eml"),
                (BytesIO(arquivo_b), "b.eml"),
            ]
        },
        content_type="multipart/form-data",
    )

    corpo = resposta.get_json()
    assert corpo["cnpj"] == corpo["cnpjs"][0]


def test_identificar_pedidos_aceita_mesma_raiz_cnpj_completo_diferente(db_temporario):
    client = _cliente()

    arquivo_a = _montar_eml_com_cnpj("31.838.128/0022-87", numero_pedido="111111")
    arquivo_b = _montar_eml_com_cnpj("31.838.128/0004-03", numero_pedido="222222")

    resposta = client.post(
        "/identificar-pedidos",
        data={
            "arquivos": [
                (BytesIO(arquivo_a), "a.eml"),
                (BytesIO(arquivo_b), "b.eml"),
            ]
        },
        content_type="multipart/form-data",
    )

    corpo = resposta.get_json()
    assert resposta.status_code == 200
    assert corpo["ok"] is True
    assert sorted(corpo["cnpjs"]) == ["31838128000403", "31838128002287"]


def test_api_vendedores_combina_varios_cnpjs(db_temporario):
    client = _cliente()
    produtos_db.importar_vendedores_normalizados(
        [
            {"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"},
            {"cnpj": "31838128000403", "codigo_vendedor": "2050", "nome_vendedor": "Maria Souza"},
        ]
    )

    resposta = client.get("/api/vendedores?cnpjs=31838128002287,31838128000403")
    corpo = resposta.get_json()

    assert resposta.status_code == 200
    assert corpo["ok"] is True
    assert {v["codigo_vendedor"] for v in corpo["vendedores"]} == {"1025", "2050"}


def test_api_vendedores_aceita_parametro_cnpj_singular(db_temporario):
    client = _cliente()
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]
    )

    resposta = client.get("/api/vendedores?cnpj=31838128002287")
    corpo = resposta.get_json()

    assert resposta.status_code == 200
    assert corpo["vendedores"] == [{"codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]


def test_api_cadastrar_vendedor_manual_grava_e_fica_disponivel(db_temporario):
    client = _cliente()
    resposta = client.post(
        "/api/vendedores",
        json={"cnpjs": ["31838128002287"], "codigo_vendedor": "9999", "nome_vendedor": "Vendedor Manual"},
    )
    corpo = resposta.get_json()

    assert resposta.status_code == 200
    assert corpo["ok"] is True
    assert {"codigo_vendedor": "9999", "nome_vendedor": "Vendedor Manual"} in corpo["vendedores"]

    # Fica gravado de verdade — não é só um valor avulso pra essa resposta.
    confirmacao = client.get("/api/vendedores?cnpj=31838128002287").get_json()
    assert {"codigo_vendedor": "9999", "nome_vendedor": "Vendedor Manual"} in confirmacao["vendedores"]


def test_api_cadastrar_vendedor_manual_aplica_a_varios_cnpjs_do_lote(db_temporario):
    client = _cliente()
    resposta = client.post(
        "/api/vendedores",
        json={"cnpjs": ["31838128002287", "31838128000403"], "codigo_vendedor": "9999", "nome_vendedor": ""},
    )
    assert resposta.get_json()["ok"] is True

    for cnpj in ("31838128002287", "31838128000403"):
        corpo = client.get(f"/api/vendedores?cnpj={cnpj}").get_json()
        assert corpo["vendedores"] == [{"codigo_vendedor": "9999", "nome_vendedor": None}]


def test_api_cadastrar_vendedor_manual_recusa_sem_codigo(db_temporario):
    client = _cliente()
    resposta = client.post("/api/vendedores", json={"cnpjs": ["31838128002287"], "codigo_vendedor": ""})

    assert resposta.status_code == 400
    assert resposta.get_json()["ok"] is False


def test_api_cadastrar_vendedor_manual_recusa_sem_cnpj(db_temporario):
    client = _cliente()
    resposta = client.post("/api/vendedores", json={"cnpjs": [], "codigo_vendedor": "9999"})

    assert resposta.status_code == 400
    assert resposta.get_json()["ok"] is False


def test_api_condicoes_pagamento_combina_varios_cnpjs(db_temporario):
    client = _cliente()
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128000403", "plpag": "002 - 30 dias"},
        ]
    )

    resposta = client.get("/api/condicoes-pagamento?cnpjs=31838128002287,31838128000403")
    corpo = resposta.get_json()

    assert resposta.status_code == 200
    assert corpo["ok"] is True
    assert sorted(corpo["condicoesPagamento"]) == ["001 - 28 dias", "002 - 30 dias"]


# ------------------------------------------------------------
# normalização da Ref + exportação do código validado do cadastro
# (nunca o EAN do e-mail, nunca o texto bruto quando a resolução deu certo)
# ------------------------------------------------------------
def _montar_eml_com_ref(ref_texto: str, ean_texto: str = "78922693") -> bytes:
    html = f"""<html><body>
<p>Numero do Pedido: 777777</p>
<p>CNPJ: 31.838.128/0022-87</p>
<table><tr><td>ITENS DO PEDIDO</td></tr></table>
<table>
<tr><td>c0</td><td>21996</td><td>c2</td><td>UN</td><td>4</td><td>2</td><td>14,98</td><td>c7</td><td>c8</td><td>c9</td><td>c10</td><td>c11</td><td>c12</td></tr>
<tr><td>Ref:{ref_texto}</td></tr>
<tr><td>EAN: {ean_texto}</td></tr>
</table>
</body></html>"""

    eml = (
        "From: teste@teste.com\r\n"
        "To: teste@teste.com\r\n"
        "Subject: teste\r\n"
        "MIME-Version: 1.0\r\n"
        "Content-Type: text/html; charset=utf-8\r\n"
        "\r\n" + html
    )
    return eml.encode("utf-8")


def _montar_eml_pedido(numero_pedido: str, ref_texto: str, cnpj: str = "31.838.128/0022-87") -> bytes:
    """Monta um .eml com um único item, número do pedido e Ref configuráveis
    — usado para testar cenários com mais de um pedido no mesmo lote."""
    html = f"""<html><body>
<p>Numero do Pedido: {numero_pedido}</p>
<p>CNPJ: {cnpj}</p>
<table><tr><td>ITENS DO PEDIDO</td></tr></table>
<table>
<tr><td>c0</td><td>21996</td><td>c2</td><td>UN</td><td>4</td><td>2</td><td>14,98</td><td>c7</td><td>c8</td><td>c9</td><td>c10</td><td>c11</td><td>c12</td></tr>
<tr><td>Ref:{ref_texto}</td></tr>
<tr><td>EAN: 78922693</td></tr>
</table>
</body></html>"""

    eml = (
        "From: teste@teste.com\r\n"
        "To: teste@teste.com\r\n"
        "Subject: teste\r\n"
        "MIME-Version: 1.0\r\n"
        "Content-Type: text/html; charset=utf-8\r\n"
        "\r\n" + html
    )
    return eml.encode("utf-8")


def _importar_produto_me0761829(client):
    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    ws.append(["1234567890123", "0502-ME0761829", "PRODUTO TESTE REF", "FAB", "TABELA A", "CX", 1, 1.0, 100, True, "DEP"])
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    resposta = client.post(
        "/cadastro/produtos",
        data={"arquivo": (buffer, "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert resposta.get_json()["ok"] is True


def test_processar_exporta_codigo_corrigido_quando_ref_tem_erro_digitacao(db_temporario):
    # Ref vem com "O" (letra) em vez de "0" (dígito): "MEO761829". A
    # normalização corrige para "ME0761829", que bate com o cadastro —
    # a coluna "Produto" do Pedido deve sair com o código corrigido/
    # validado do cadastro, não o texto bruto do e-mail.
    client = _cliente()
    _importar_produto_me0761829(client)

    resposta = _processar(client, {
        "arquivos": (BytesIO(_montar_eml_com_ref("MEO761829")), "pedido.eml"),
        "vendedor": "1025",
        "aplicar_condicao_para_todos": "true",
        "condicao_pagamento": "001",
    })

    assert resposta.status_code == 200
    wb = load_workbook(BytesIO(resposta.data))
    produtos_no_pedido = [row[5].value for row in wb.active.iter_rows(min_row=2)]
    assert produtos_no_pedido == ["0502-ME0761829"]


def test_processar_nunca_usa_ean_do_email_para_resolver(db_temporario):
    # O e-mail traz um EAN (78922693, padrão do helper) que não bate com
    # o EAN cadastrado para o produto (1234567890123) — mas isso não deve
    # importar: só a Ref decide. Aqui a Ref não bate com nada no cadastro
    # (produto genuinamente não cadastrado), então o item deve ficar
    # "não encontrado" (permanece no Pedido, sem usar o EAN como atalho).
    client = _cliente()
    _importar_produto_me0761829(client)

    resposta = _processar(client, {
        "arquivos": (BytesIO(_montar_eml_com_ref("ME9999999", ean_texto="1234567890123")), "pedido.eml"),
        "vendedor": "1025",
        "aplicar_condicao_para_todos": "true",
        "condicao_pagamento": "001",
    })

    assert resposta.status_code == 200
    wb = load_workbook(BytesIO(resposta.data))
    ws = wb.active
    produtos_no_pedido = [row[5].value for row in ws.iter_rows(min_row=2)]
    # Continua no pedido (produto não encontrado não é cortado — ver 5.3),
    # mas com o texto BRUTO (não resolveu, não há o que corrigir).
    assert produtos_no_pedido == ["0502-ME9999999"]
    # E a linha agora vem marcada em vermelho — o bug que deixava "não
    # encontrado" passar sem nenhum alerta visual foi corrigido junto.
    linha = next(row for row in ws.iter_rows(min_row=2))
    assert all(celula.font.color.rgb == "FFFF0000" for celula in linha)


# ------------------------------------------------------------
# /processar assíncrono: contador de progresso real "x/total"
# ------------------------------------------------------------
def test_processar_devolve_job_id_e_total_imediatamente(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = client.post(
            "/processar",
            data={
                "arquivos": (f, "pedido_exemplo_1.msg"),
                "vendedor": "1025",
                "condicao_pagamento": "001",
            },
            content_type="multipart/form-data",
        )

    assert resposta.status_code == 202
    corpo = resposta.get_json()
    assert corpo["ok"] is True
    assert corpo["total"] == 1
    assert corpo["job_id"]


def test_processar_status_avanca_processados_ate_total(db_com_dados):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = client.post(
            "/processar",
            data={
                "arquivos": (f, "pedido_exemplo_1.msg"),
                "vendedor": "1025",
                "condicao_pagamento": "001",
            },
            content_type="multipart/form-data",
        )

    job_id = resposta.get_json()["job_id"]
    status = _esperar_job_concluir(client, job_id)

    assert status["ok"] is True
    assert status["processados"] == status["total"] == 1


def test_processar_status_404_quando_job_nao_existe(db_com_dados):
    client = _cliente()
    resposta = client.get("/processar-status/job-inexistente")
    assert resposta.status_code == 404


# ------------------------------------------------------------
# Entrada por .pdf — um arquivo pode trazer vários pedidos (um por filial)
# ------------------------------------------------------------
def test_processar_pdf_gera_um_arquivo_por_pedido_encontrado(db_com_dados):
    # Fixture real de 17 páginas / 8 pedidos (ver test_pedido_parser.py).
    # Nenhum produto do cadastro de amostra bate com as Refs reais do PDF,
    # então todo item fica "não encontrado" (permanece no Pedido, não vai
    # pra Falta) — o que importa aqui é confirmar que o arquivo inteiro
    # vira 8 planilhas de Pedido distintas, uma por filial do cliente.
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.pdf", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.pdf"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
        })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()
        nomes_pedido = [n for n in nomes if n.startswith("Pedido_")]
        assert len(nomes_pedido) == 8

        nome_8779731 = next(n for n in nomes_pedido if "8779731" in n)
        wb = load_workbook(BytesIO(zip_arquivo.read(nome_8779731)))
        produtos = [row[5].value for row in wb.active.iter_rows(min_row=2)]
        assert "0502-ME0776572" in produtos


def test_processar_resultado_409_enquanto_nao_concluido(db_com_dados, monkeypatch):
    # Trava a resolução do cadastro por tempo suficiente pra garantir que o
    # job ainda esteja rodando quando consultarmos /processar-resultado.
    resolver_original = produtos_db.resolver_itens_com_detalhes

    def _resolver_lento(itens, cnpj_cliente):
        time.sleep(0.3)
        return resolver_original(itens, cnpj_cliente)

    monkeypatch.setattr(produtos_db, "resolver_itens_com_detalhes", _resolver_lento)

    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = client.post(
            "/processar",
            data={
                "arquivos": (f, "pedido_exemplo_1.msg"),
                "vendedor": "1025",
                "condicao_pagamento": "001",
            },
            content_type="multipart/form-data",
        )

    job_id = resposta.get_json()["job_id"]
    resultado = client.get(f"/processar-resultado/{job_id}")
    assert resultado.status_code == 409


def test_processar_resultado_404_quando_job_nao_existe(db_com_dados):
    client = _cliente()
    resposta = client.get("/processar-resultado/job-inexistente")
    assert resposta.status_code == 404


def test_processar_resultado_so_pode_ser_buscado_uma_vez(db_com_dados):
    # O job é removido da memória depois de servido — evita acumular
    # resultados grandes (xlsx/zip) indefinidamente em memória.
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resposta = client.post(
            "/processar",
            data={
                "arquivos": (f, "pedido_exemplo_1.msg"),
                "vendedor": "1025",
                "condicao_pagamento": "001",
            },
            content_type="multipart/form-data",
        )

    job_id = resposta.get_json()["job_id"]
    _esperar_job_concluir(client, job_id)

    primeira = client.get(f"/processar-resultado/{job_id}")
    segunda = client.get(f"/processar-resultado/{job_id}")
    assert primeira.status_code == 200
    assert segunda.status_code == 404


# ------------------------------------------------------------
# Pedido onde todos os itens são falta: nenhum Pedido_...xlsx é gerado
# ------------------------------------------------------------
def _importar_produto_inativo(client):
    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    # Sem letra "O" na Ref de propósito — normalizar_referencia troca "O"
    # por "0" depois de "ME", então um "MEINATIVO" sairia como "MEINATIV0"
    # e nunca bateria com o cadastro.
    ws.append(["1111111111111", "0502-MEINATIVA", "PRODUTO INATIVO", "FAB", "TABELA A", "CX", 1, 1.0, 100, False, "DEP"])
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    resposta = client.post(
        "/cadastro/produtos",
        data={"arquivo": (buffer, "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert resposta.get_json()["ok"] is True


def test_processar_nao_gera_pedido_quando_todos_itens_sao_falta(db_temporario):
    # Único item do pedido está inativo -> é falta e é cortado. Sobrando
    # zero itens pro Pedido, ele não deve ser gerado — só a Falta, baixada
    # direto (lote de um arquivo só, sem erro) sem precisar de zip.
    client = _cliente()
    _importar_produto_inativo(client)

    resposta = _processar(client, {
        "arquivos": (BytesIO(_montar_eml_pedido("555555", "MEINATIVA")), "pedido.eml"),
        "vendedor": "1025",
        "aplicar_condicao_para_todos": "true",
        "condicao_pagamento": "001",
    })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    nome = resposta.headers.get("Content-Disposition") or ""
    assert "Critica_" in nome
    assert "Pedido_" not in nome

    wb_falta = load_workbook(BytesIO(resposta.data))
    linha = [cell.value for cell in wb_falta.active[2]]
    assert linha[4] == "0502-MEINATIVA"
    assert linha[13] == "Item inativo"


def test_processar_zip_tem_aviso_quando_um_pedido_fica_sem_itens(db_temporario):
    # Lote com dois pedidos: um com o único item inativo (fica só na
    # Falta, sem Pedido gerado) e outro normal. O zip deve trazer o
    # Pedido do segundo, a Falta do primeiro, NÃO o Pedido do primeiro,
    # e um avisos.txt explicando o motivo.
    # Os dois produtos vão num único upload (em vez de dois) — importações
    # separadas na mesma execução do teste caem no mesmo timestamp padrão
    # de criação do openpyxl e a segunda é recusada como "já importada".
    client = _cliente()
    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    ws.append(["1111111111111", "0502-MEINATIVA", "PRODUTO INATIVO", "FAB", "TABELA A", "CX", 1, 1.0, 100, False, "DEP"])
    ws.append(["2222222222222", "0502-MEOK", "PRODUTO OK", "FAB", "TABELA A", "CX", 1, 10.0, 100, True, "DEP"])
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    resposta_cadastro = client.post(
        "/cadastro/produtos",
        data={"arquivo": (buffer, "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert resposta_cadastro.get_json()["ok"] is True

    resposta = _processar(client, {
        "arquivos": [
            (BytesIO(_montar_eml_pedido("555555", "MEINATIVA")), "pedido_sem_item.eml"),
            (BytesIO(_montar_eml_pedido("666666", "MEOK")), "pedido_normal.eml"),
        ],
        "vendedor": "1025",
        "aplicar_condicao_para_todos": "true",
        "condicao_pagamento": "001",
    })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()
        assert any(n.startswith("Critica_") and "555555" in n for n in nomes)
        assert not any(n.startswith("Pedido_") and "555555" in n for n in nomes)
        assert any(n.startswith("Pedido_") and "666666" in n for n in nomes)
        assert "avisos.txt" in nomes

        aviso = zip_arquivo.read("avisos.txt").decode("utf-8")
        assert "555555" in aviso
        assert "nenhum Pedido gerado" in aviso


# ------------------------------------------------------------
# Opção "juntar pedidos num único arquivo" — Falta continua por pedido
# ------------------------------------------------------------
def test_processar_juntar_pedidos_pdf_gera_um_unico_arquivo_combinado(db_com_dados):
    # Mesmo PDF real de 8 pedidos/121 itens do teste de PDF acima, agora com
    # juntar_pedidos_em_um_arquivo=true — deve virar 1 Pedido só (não 8).
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.pdf", "rb") as f:
        resposta = _processar(client, {
            "arquivos": (f, "pedido_exemplo_1.pdf"),
            "vendedor": "1025",
            "condicao_pagamento": "001",
            "juntar_pedidos_em_um_arquivo": "true",
        })

    assert resposta.status_code == 200
    # Sem nenhuma Falta (catálogo de amostra não bate com os produtos reais
    # do PDF) e com tudo combinado num arquivo só, o lote inteiro vira um
    # único arquivo de saída — baixa o .xlsx direto, sem zip.
    assert resposta.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    nome = resposta.headers.get("Content-Disposition") or ""
    assert "combinado" in nome

    wb = load_workbook(BytesIO(resposta.data))
    linhas = list(wb.active.iter_rows(min_row=2, values_only=True))
    assert len(linhas) == 121

    # Linhas de pedidos diferentes citam o número do seu próprio pedido
    # na "Mensagem Nota Fiscal" (última coluna) — não ficam todas iguais.
    mensagens = {linha[-1] for linha in linhas}
    assert "NF rerente ao pedido 8779731" in mensagens
    assert "NF rerente ao pedido 8779736" in mensagens


def test_processar_juntar_pedidos_mantem_falta_separada_por_pedido(db_temporario):
    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    # Sem letra "O" nas Refs de propósito — normalizar_referencia troca "O"
    # por "0" depois de "ME" (ver test_processar_nao_gera_pedido_quando_todos_itens_sao_falta).
    # MEABC1: preço de tabela igual ao do pedido (14,98) -> sem divergência,
    # sobrevive e vai pro Pedido combinado.
    ws.append(["1111111111111", "0502-MEABC1", "PRODUTO OK", "FAB", "TABELA A", "CX", 1, 14.98, 100, True, "DEP"])
    # MEABC2: preço de tabela bem maior -> divergência, cortado pra Falta.
    ws.append(["2222222222222", "0502-MEABC2", "PRODUTO DIVERGENTE", "FAB", "TABELA A", "CX", 1, 50.0, 100, True, "DEP"])
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    client = _cliente()
    resposta_cadastro = client.post(
        "/cadastro/produtos",
        data={"arquivo": (buffer, "produtos.xlsx")},
        content_type="multipart/form-data",
    )
    assert resposta_cadastro.get_json()["ok"] is True

    resposta = _processar(client, {
        "arquivos": [
            (BytesIO(_montar_eml_pedido("777771", "MEABC1")), "pedido_ok.eml"),
            (BytesIO(_montar_eml_pedido("777772", "MEABC2")), "pedido_divergente.eml"),
        ],
        "vendedor": "1025",
        "aplicar_condicao_para_todos": "true",
        "condicao_pagamento": "001",
        "juntar_pedidos_em_um_arquivo": "true",
    })

    assert resposta.status_code == 200
    assert resposta.mimetype == "application/zip"

    with zipfile.ZipFile(BytesIO(resposta.data)) as zip_arquivo:
        nomes = zip_arquivo.namelist()

        nomes_pedido = [n for n in nomes if n.startswith("Pedido_")]
        assert len(nomes_pedido) == 1
        assert "combinado" in nomes_pedido[0]

        wb_pedido = load_workbook(BytesIO(zip_arquivo.read(nomes_pedido[0])))
        produtos_combinados = [row[5].value for row in wb_pedido.active.iter_rows(min_row=2)]
        assert produtos_combinados == ["0502-MEABC1"]

        # Crítica continua uma por pedido, não combinada.
        assert any(n.startswith("Critica_") and "777772" in n for n in nomes)
        assert not any(n.startswith("Critica_") and "777771" in n for n in nomes)
        assert not any("combinado" in n and n.startswith("Critica_") for n in nomes)


# ------------------------------------------------------------
# /api/pasta-pedidos/identificar
# ------------------------------------------------------------
def test_api_pasta_pedidos_identificar_traz_pedido_cnpj_razao_social_e_data(db_temporario):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = client.post(
            "/api/pasta-pedidos/identificar",
            data={"arquivos": (f, "pedido_exemplo_1.msg")},
            content_type="multipart/form-data",
        )

    dados = resp.get_json()
    assert resp.status_code == 200
    assert dados["ok"] is True

    info = dados["arquivos"]["pedido_exemplo_1.msg"]
    assert info["ok"] is True
    assert len(info["pedidos"]) == 1
    assert info["pedidos"][0]["numeroPedido"] == "8595308"
    assert info["pedidos"][0]["cnpj"] == "31838128002287"
    assert info["pedidos"][0]["razaoSocial"] == "DISTRIBUICAO DE ALIMENTOS VANGUARDA S/A - V22-HOMERO"
    assert info["pedidos"][0]["dataEmissao"] == "21/07/2026"
    assert info["pedidos"][0]["valorTotalPedido"] == pytest.approx(2907.17)


def test_api_pasta_pedidos_identificar_nunca_recusa_o_lote_por_um_arquivo_ruim(db_temporario):
    client = _cliente()
    with open(FIXTURES_DIR / "pedido_exemplo_1.msg", "rb") as f:
        resp = client.post(
            "/api/pasta-pedidos/identificar",
            data={
                "arquivos": [(f, "pedido_exemplo_1.msg"), (BytesIO(b"nao e nada"), "invalido.pdf")],
            },
            content_type="multipart/form-data",
        )

    dados = resp.get_json()
    assert resp.status_code == 200
    assert dados["ok"] is True
    assert dados["arquivos"]["pedido_exemplo_1.msg"]["ok"] is True
    assert dados["arquivos"]["invalido.pdf"]["ok"] is False


# ------------------------------------------------------------
# /relatorios e /api/relatorios/*
# ------------------------------------------------------------
def test_relatorios_pagina_carrega(db_temporario):
    client = _cliente()
    resp = client.get("/relatorios")
    assert resp.status_code == 200


def test_ajuda_pagina_carrega(db_temporario):
    client = _cliente()
    resp = client.get("/ajuda")
    assert resp.status_code == 200


@pytest.mark.parametrize("tipo", [
    "criticas", "pedidos", "clientes", "produtos", "motivos-critica",
    "produtos-criticados", "clientes-taxa-critica", "vendedores-taxa-critica",
])
def test_api_relatorio_tipos_validos_devolvem_ok(db_temporario, tipo):
    client = _cliente()
    resp = client.get(f"/api/relatorios/{tipo}")
    dados = resp.get_json()

    assert resp.status_code == 200
    assert dados["ok"] is True
    assert dados["linhas"] == []
    assert len(dados["cabecalho"]) == len(dados["colunas"])


def test_api_relatorio_tipo_invalido_devolve_404(db_temporario):
    client = _cliente()
    resp = client.get("/api/relatorios/tipo-que-nao-existe")
    assert resp.status_code == 404


def test_api_relatorio_filtra_por_cnpj_raiz(db_temporario):
    produtos_db.registrar_pedido_processado("111", "11222333000181", "Filial A", "8888", "cond", "a.eml", [], [])
    produtos_db.registrar_pedido_processado("222", "99888777000199", "Outra Empresa", "8888", "cond", "b.eml", [], [])
    client = _cliente()

    resp = client.get("/api/relatorios/pedidos?cnpj_raiz=11222333")
    dados = resp.get_json()

    assert resp.status_code == 200
    assert [linha["numero_pedido"] for linha in dados["linhas"]] == ["111"]


def test_api_relatorio_exportar_formato_invalido_devolve_400(db_temporario):
    client = _cliente()
    resp = client.get("/api/relatorios/pedidos/exportar/csv")
    assert resp.status_code == 400


@pytest.mark.parametrize("formato,mimetype", [
    ("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    ("pdf", "application/pdf"),
])
def test_api_relatorio_exportar_devolve_arquivo(db_temporario, formato, mimetype):
    produtos_db.registrar_pedido_processado(
        "123456", "31838128002287", "CLIENTE TESTE LTDA", "8888", "RPPI - 55 DIAS", "pedido.eml",
        itens_pedido=[{
            "codigo_acrus": "21996", "codigo_produto": "0502-ME0006867", "ean": "78922693",
            "descricao": "PRODUTO A", "quantidade": 8, "preco_unitario": 14.98, "valor_total": 119.84,
        }],
        itens_critica=[],
    )

    client = _cliente()
    resp = client.get(f"/api/relatorios/pedidos/exportar/{formato}")

    assert resp.status_code == 200
    assert resp.mimetype == mimetype
    assert len(resp.data) > 0


# ------------------------------------------------------------
# /api/salesforce/sync-sellers — trava de reconciliação e "forcar"
# ------------------------------------------------------------
def _registro_vendedor_salesforce(cnpj, codigo_vendedor, nome="VENDEDOR TESTE"):
    return {
        "BRV_CNPJ__c": cnpj,
        "cgcloud__Org_Unit__r": {"UserExternalId__c": codigo_vendedor, "Name": nome},
    }


def test_sync_sellers_sem_forcar_aborta_quando_removeria_demais(db_temporario):
    # Mesmo cenário real do usuário: cadastro já tem vários vendedores
    # vindos de uma sincronização anterior (origem="salesforce"), a
    # consulta configurada (ou a SOQL da extensão) traz só um subconjunto
    # estreito -> a reconciliação removeria a maioria, o que é bloqueado
    # por segurança sem confirmação explícita.
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": f"3183812800228{i}", "codigo_vendedor": str(i), "nome_vendedor": "V"} for i in range(10)],
        origem="salesforce",
    )

    client = _cliente()
    resp = client.post(
        "/api/salesforce/sync-sellers",
        json={
            "success": True,
            "records": [_registro_vendedor_salesforce("31838128002280", "0")],
        },
    )

    assert resp.status_code == 409
    corpo = resp.get_json()
    assert corpo["success"] is False
    assert corpo["error"]["code"] == "RECONCILIACAO_ABORTADA"

    vendedores_depois = produtos_db.listar_vendedores("31838128002281")
    assert len(vendedores_depois) == 1  # nada foi alterado


def test_sync_sellers_com_forcar_aplica_a_remocao(db_temporario):
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": f"3183812800228{i}", "codigo_vendedor": str(i), "nome_vendedor": "V"} for i in range(10)],
        origem="salesforce",
    )

    client = _cliente()
    resp = client.post(
        "/api/salesforce/sync-sellers",
        json={
            "success": True,
            "records": [_registro_vendedor_salesforce("31838128002280", "0")],
            "forcar": True,
        },
    )

    assert resp.status_code == 200
    corpo = resp.get_json()
    assert corpo["success"] is True
    assert corpo["totalLinhasRemovidas"] == 9

    assert len(produtos_db.listar_vendedores("31838128002280")) == 1
    assert len(produtos_db.listar_vendedores("31838128002281")) == 0  # removido de verdade


def test_sync_sellers_com_forcar_preserva_vendedor_cadastrado_manualmente(db_temporario):
    # Mesmo com forcar=True, um vendedor cadastrado via POST /api/vendedores
    # (origem="manual") nunca pode ser removido pela sincronização, mesmo
    # que ele não venha no lote dela -- só quem veio de uma sincronização
    # anterior (origem="salesforce") está sujeito à reconciliação.
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002280", "codigo_vendedor": "1", "nome_vendedor": "V"}],
        origem="salesforce",
    )
    client = _cliente()
    resp_manual = client.post(
        "/api/vendedores",
        json={"cnpjs": ["31838128002280"], "codigo_vendedor": "9999", "nome_vendedor": "Manual"},
    )
    assert resp_manual.get_json()["ok"] is True

    resp = client.post(
        "/api/salesforce/sync-sellers",
        json={
            "success": True,
            "records": [_registro_vendedor_salesforce("31838128002280", "0")],
            "forcar": True,
        },
    )

    assert resp.status_code == 200
    codigos = {v["codigo_vendedor"] for v in produtos_db.listar_vendedores("31838128002280")}
    assert codigos == {"0", "9999"}  # "1" (salesforce) sumiu, "9999" (manual) sobreviveu
