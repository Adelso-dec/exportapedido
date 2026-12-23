from pathlib import Path

import pytest
from openpyxl import load_workbook

from pedido_parser import (
    CABECALHO,
    CABECALHO_FALTAS,
    RE_PDF_BLOCO_NUMERICO,
    RE_PDF_REF,
    _codigos_cliente_por_item_pdf,
    _desmembrar_bloco_numerico,
    _referencias_por_item_pdf,
    avaliar_falta,
    criar_planilha_faltas,
    criar_planilha_pedido,
    escolher_embalagem_exportacao,
    _calcular_valor_total_itens,
    calcular_linhas_critica,
    extrair_cnpj,
    extrair_itens_de_pdf,
    extrair_itens_do_email,
    extrair_numero_pedido,
    extrair_razao_social_email,
    extrair_razao_social_pdf,
    formatar_quantidade,
    gerar_nome_arquivo_critica,
    gerar_nome_arquivo_pedido,
    normalizar_referencia,
    parse_numero,
    parsear_arquivo_pedido,
    preco_unitario_normalizado,
)

ITEM_EXEMPLO = {
    "cnpj": "31838128002287",
    "vendedor": "8888",
    "filial": "050201",
    "tipo": "Pedido Padrão",
    "condicao_pagamento": "RPPI - 55 DIAS",
    "produto": "0502-ABC123",
    "emb": "UN",
    "quantidade": 2,
    "referencia": "ABC123",
    "codigo_acrus": "9248",
    "ean": "",
    "preco_pedido": 9.5,
}

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"


# ------------------------------------------------------------
# extrair_numero_pedido
# ------------------------------------------------------------
def test_extrair_numero_pedido_com_rotulo_completo():
    assert extrair_numero_pedido("Número do Pedido: 12345") == "12345"


def test_extrair_numero_pedido_com_rotulo_curto():
    assert extrair_numero_pedido("Pedido: 987") == "987"


def test_extrair_numero_pedido_ausente():
    assert extrair_numero_pedido("nenhuma referência aqui") == "SEM_NUMERO"


# ------------------------------------------------------------
# extrair_cnpj
# ------------------------------------------------------------
def test_extrair_cnpj_remove_pontuacao():
    assert extrair_cnpj("CNPJ: 31.838.128/0012-05") == "31838128001205"


def test_extrair_cnpj_ausente():
    assert extrair_cnpj("sem cnpj no texto") == "SEM_CNPJ"


def test_extrair_cnpj_ignora_cnpj_do_fornecedor():
    # Mesma estrutura dos .msg reais: CNPJ do cliente primeiro (bloco
    # "DADOS DA EMPRESA"), depois o bloco "Fornecedor:" com o CNPJ de
    # quem está enviando o pedido — extrair_cnpj deve pegar o do cliente,
    # não o do fornecedor que aparece depois.
    texto = (
        "DADOS DA EMPRESA CNPJ:   31.838.128/0022-87 Insc. Estadual "
        "Fornecedor: 167292 - J R ATACADISTA "
        "CNPJ: 22.417.427/0001-22 Insc.Estadual: 195590058"
    )
    assert extrair_cnpj(texto) == "31838128002287"


def test_extrair_cnpj_pega_o_primeiro_quando_nao_ha_marcador_fornecedor():
    texto = "CNPJ: 11.222.333/0001-81 algum outro texto CNPJ: 99.888.777/0001-10"
    assert extrair_cnpj(texto) == "11222333000181"


# ------------------------------------------------------------
# parse_numero / formatar_quantidade
# ------------------------------------------------------------
def test_parse_numero_inteiro():
    assert parse_numero(" 10 ") == 10.0


def test_parse_numero_decimal_formato_brasileiro():
    assert parse_numero("1,5") == 1.5


def test_parse_numero_vazio_gera_erro():
    with pytest.raises(ValueError):
        parse_numero("   ")


def test_parse_numero_none_gera_erro():
    with pytest.raises(ValueError):
        parse_numero(None)


def test_parse_numero_invalido_gera_erro():
    with pytest.raises(ValueError):
        parse_numero("abc")


def test_formatar_quantidade_inteiro_vira_int():
    assert formatar_quantidade(8.0) == 8
    assert isinstance(formatar_quantidade(8.0), int)


def test_formatar_quantidade_mantem_decimal():
    assert formatar_quantidade(1.5) == 1.5
    assert isinstance(formatar_quantidade(1.5), float)


# ------------------------------------------------------------
# extrair_itens_do_email (usando .msg reais como fixture)
# ------------------------------------------------------------
def test_extrair_itens_pedido_exemplo_1():
    conteudo = (FIXTURES_DIR / "pedido_exemplo_1.msg").read_bytes()
    numero_pedido, cnpj_cliente, razao_social, data_emissao, itens = extrair_itens_do_email(conteudo, "pedido_exemplo_1.msg")

    assert numero_pedido == "8595308"
    assert cnpj_cliente == "31838128002287"
    assert razao_social == "DISTRIBUICAO DE ALIMENTOS VANGUARDA S/A - V22-HOMERO"
    assert data_emissao == "21/07/2026"
    assert len(itens) == 28
    for item in itens:
        assert item["cnpj"] == cnpj_cliente

    # Quantidade = Emb x Qtde do e-mail.
    # 1º item: Emb=4, Qtde=2 -> 8. 2º item: Emb=12, Qtde=2 -> 24.
    assert itens[0]["quantidade"] == 8
    assert itens[1]["quantidade"] == 24

    # EAN extraído da linha logo abaixo da referência.
    assert itens[0]["ean"] == "78922693"
    assert itens[1]["ean"] == "7891104393067"
    assert itens[0]["referencia"] == "ME0006867"
    assert itens[0]["produto"] == "0502-ME0006867"

    # Cód. Acrus: código numérico da coluna "Produto" da tabela do e-mail
    # (coluna à esquerda do Descritivo), diferente da Ref (alfanumérica).
    assert itens[0]["codigo_acrus"] == "21996"

    # Preço Un. extraído da tabela do e-mail (formato brasileiro, "14,98").
    assert itens[0]["preco_pedido"] == 14.98
    for item in itens:
        assert isinstance(item["preco_pedido"], (int, float))


def test_extrair_itens_pedido_exemplo_2():
    conteudo = (FIXTURES_DIR / "pedido_exemplo_2.msg").read_bytes()
    numero_pedido, cnpj_cliente, razao_social, data_emissao, itens = extrair_itens_do_email(conteudo, "pedido_exemplo_2.msg")

    assert numero_pedido == "8595385"
    assert cnpj_cliente == "31838128000403"
    assert razao_social == "DISTRIBUICAO DE ALIMENTOS VANGUARDA S/A - V04-AEROPORT"
    assert data_emissao == "21/07/2026"
    assert len(itens) == 4

    # 1º item: Emb=12, Qtde=1 -> 12. 2º item: Emb=6, Qtde=1 -> 6.
    assert itens[0]["quantidade"] == 12
    assert itens[1]["quantidade"] == 6

    for item in itens:
        assert isinstance(item["preco_pedido"], (int, float))


def _montar_eml_com_item(ref_texto: str) -> bytes:
    """Monta um .eml mínimo com um único item, para testar a extração da Ref."""
    html = f"""<html><body>
<p>Numero do Pedido: 999999</p>
<p>CNPJ: 12.345.678/0001-95</p>
<table><tr><td>ITENS DO PEDIDO</td></tr></table>
<table>
<tr><td>c0</td><td>21996</td><td>c2</td><td>UN</td><td>4</td><td>2</td><td>14,98</td><td>c7</td><td>c8</td><td>c9</td><td>c10</td><td>c11</td><td>c12</td></tr>
<tr><td>{ref_texto}</td></tr>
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


def test_extrair_itens_remove_prefixo_de_filial_duplicado_na_referencia():
    # O e-mail às vezes já traz a Ref com um prefixo de filial (ex.: "0503-"),
    # diferente do prefixo fixo "0502-" que o sistema usa. Sem tratamento,
    # isso gera "0502-0503-ME0005467" na coluna Produto.
    conteudo = _montar_eml_com_item("Ref:0503-ME0005467")
    _, _, _, _, itens = extrair_itens_do_email(conteudo, "teste.eml")

    assert itens[0]["referencia"] == "ME0005467"
    assert itens[0]["produto"] == "0502-ME0005467"


def test_extrair_itens_mantem_referencia_sem_prefixo_numerico():
    conteudo = _montar_eml_com_item("Ref:ME0005467")
    _, _, _, _, itens = extrair_itens_do_email(conteudo, "teste.eml")

    assert itens[0]["referencia"] == "ME0005467"
    assert itens[0]["produto"] == "0502-ME0005467"


def test_extrair_itens_nao_remove_prefixo_com_menos_de_4_digitos():
    # Só remove prefixos de exatamente 4 dígitos (padrão de código de filial,
    # ex.: 0502, 0503). Um prefixo mais curto não é considerado ruído.
    conteudo = _montar_eml_com_item("Ref:123-ME0005467")
    _, _, _, _, itens = extrair_itens_do_email(conteudo, "teste.eml")

    assert itens[0]["referencia"] == "123-ME0005467"
    assert itens[0]["produto"] == "0502-123-ME0005467"


def test_extrair_itens_corrige_letra_o_no_lugar_do_zero():
    # Erro real observado: "O" (letra) em vez de "0" (dígito) na Ref —
    # "ME" é o único trecho alfabético válido do código.
    conteudo = _montar_eml_com_item("Ref:MEO761829")
    _, _, _, _, itens = extrair_itens_do_email(conteudo, "teste.eml")

    assert itens[0]["referencia"] == "ME0761829"
    assert itens[0]["produto"] == "0502-ME0761829"


def test_extrair_itens_nao_adiciona_prefixo_me_ausente():
    # Ref só com dígitos, sem o prefixo "ME": não há certeza de qual é o
    # código pretendido, então não se arrisca um prefixo — a referência
    # fica como está e o item será "não encontrado" (pintado em vermelho).
    conteudo = _montar_eml_com_item("Ref:112939")
    _, _, _, _, itens = extrair_itens_do_email(conteudo, "teste.eml")

    assert itens[0]["referencia"] == "112939"
    assert itens[0]["produto"] == "0502-112939"


# ------------------------------------------------------------
# normalizar_referencia
# ------------------------------------------------------------
def test_normalizar_referencia_corrige_letra_o():
    assert normalizar_referencia("MEO761829") == "ME0761829"


def test_normalizar_referencia_corrige_letra_o_minuscula():
    assert normalizar_referencia("meo761829") == "ME0761829"


def test_normalizar_referencia_nao_adiciona_prefixo_ausente():
    assert normalizar_referencia("112939") == "112939"


def test_normalizar_referencia_ja_correta_nao_muda():
    assert normalizar_referencia("ME0006867") == "ME0006867"


def test_normalizar_referencia_nao_reconhecida_mantem_sem_alteracao():
    # Não é só dígitos, nem começa com "ME" — não tem certeza suficiente
    # pra "corrigir", então mantém como está (ex.: prefixo de filial que
    # escapou da remoção de 4 dígitos).
    assert normalizar_referencia("123-ME0005467") == "123-ME0005467"


def test_normalizar_referencia_vazia():
    assert normalizar_referencia("") == ""


def test_calcular_valor_total_itens_soma_quantidade_vezes_preco():
    itens = [
        {"quantidade": 2, "preco_pedido": 10.0},
        {"quantidade": 3, "preco_pedido": 5.5},
    ]
    assert _calcular_valor_total_itens(itens) == pytest.approx(36.5)


def test_calcular_valor_total_itens_ignora_item_sem_quantidade_ou_preco():
    itens = [
        {"quantidade": None, "preco_pedido": 10.0},
        {"quantidade": 2, "preco_pedido": None},
        {"quantidade": 3, "preco_pedido": 5.0},
    ]
    assert _calcular_valor_total_itens(itens) == pytest.approx(15.0)


def test_extrair_razao_social_email_sem_marcador_devolve_vazio():
    assert extrair_razao_social_email("texto qualquer sem o marcador esperado") == ""


def test_extrair_razao_social_pdf_sem_marcador_devolve_vazio():
    assert extrair_razao_social_pdf("texto qualquer sem o marcador esperado") == ""


def test_extrair_itens_tipo_nao_suportado():
    with pytest.raises(ValueError):
        extrair_itens_do_email(b"conteudo qualquer", "arquivo.txt")


# ------------------------------------------------------------
# criar_planilha_pedido
# ------------------------------------------------------------
def test_criar_planilha_pedido_gera_cabecalho_e_linhas():
    buffer = criar_planilha_pedido([ITEM_EXEMPLO], "12345")

    wb = load_workbook(buffer)
    ws = wb.active
    header = tuple(cell.value for cell in ws[1])
    assert list(header) == CABECALHO
    assert ws.max_row == 2
    assert tuple(cell.value for cell in ws[2]) == (
        "31838128002287", "8888", "050201", "Pedido Padrão", "RPPI - 55 DIAS", "0502-ABC123", "UN", 2,
        "NF rerente ao pedido 12345",
    )


def test_criar_planilha_pedido_largura_das_colunas_segue_o_cabecalho():
    # Sem isso, o Excel abre com a largura padrão genérica, cortando
    # visualmente até o próprio título da coluna (ex.: "Condição de
    # Pagamento", 9 colunas acima têm nomes mais longos que o padrão).
    buffer = criar_planilha_pedido([ITEM_EXEMPLO], "12345")
    ws = load_workbook(buffer).active

    for indice, titulo in enumerate(CABECALHO, start=1):
        letra = ws.cell(row=1, column=indice).column_letter
        assert ws.column_dimensions[letra].width == len(titulo) + 2


def test_criar_planilha_pedido_sem_validacoes_nao_marca_nada():
    buffer = criar_planilha_pedido([ITEM_EXEMPLO], "12345")
    ws = load_workbook(buffer).active

    celula = ws.cell(row=2, column=1)
    cor_fonte = celula.font.color
    assert cor_fonte is None or cor_fonte.rgb != "FFFF0000"
    assert ws.cell(row=2, column=8).fill.fgColor.rgb in (None, "00000000")


def test_criar_planilha_pedido_marca_fonte_vermelha_quando_nao_encontrado():
    validacoes = [{"encontrado": False, "ativo": None, "estoque": None}]
    buffer = criar_planilha_pedido([ITEM_EXEMPLO], "12345", validacoes)
    ws = load_workbook(buffer).active

    for coluna in range(1, len(CABECALHO) + 1):
        assert ws.cell(row=2, column=coluna).font.color.rgb == "FFFF0000"


def test_criar_planilha_pedido_marca_fonte_vermelha_quando_inativo():
    validacoes = [{"encontrado": True, "ativo": False, "estoque": 100}]
    buffer = criar_planilha_pedido([ITEM_EXEMPLO], "12345", validacoes)
    ws = load_workbook(buffer).active

    for coluna in range(1, len(CABECALHO) + 1):
        assert ws.cell(row=2, column=coluna).font.color.rgb == "FFFF0000"


def test_criar_planilha_pedido_nao_marca_quando_estoque_suficiente():
    validacoes = [{"encontrado": True, "ativo": True, "estoque": 50}]
    buffer = criar_planilha_pedido([ITEM_EXEMPLO], "12345", validacoes)
    ws = load_workbook(buffer).active

    celula_quantidade = ws.cell(row=2, column=8)
    assert celula_quantidade.fill.fgColor.rgb in (None, "00000000")
    assert celula_quantidade.comment is None


def test_criar_planilha_pedido_pinta_amarelo_quando_mantido_por_divergencia():
    buffer = criar_planilha_pedido(
        [ITEM_EXEMPLO], "12345", mantidos_por_divergencia=[True]
    )
    ws = load_workbook(buffer).active

    for coluna in range(1, len(CABECALHO) + 1):
        assert ws.cell(row=2, column=coluna).fill.fgColor.rgb == "FFFFF200"


def test_criar_planilha_pedido_mantido_por_divergencia_ignora_validacao():
    # Quando mantido_por_divergencia é True, pinta amarelo e não aplica o
    # vermelho de validação — os dois nunca deveriam coexistir na prática
    # (mantido só ocorre quando a única crítica é divergência de preço),
    # mas o código não deve tentar aplicar os dois à mesma célula.
    validacoes = [{"encontrado": False, "ativo": None, "estoque": None}]
    buffer = criar_planilha_pedido(
        [ITEM_EXEMPLO], "12345", validacoes, mantidos_por_divergencia=[True]
    )
    ws = load_workbook(buffer).active

    celula = ws.cell(row=2, column=1)
    assert celula.fill.fgColor.rgb == "FFFFF200"
    cor_fonte = celula.font.color
    assert cor_fonte is None or cor_fonte.rgb != "FFFF0000"


def test_criar_planilha_pedido_pinta_azul_quando_ajustado_por_estoque():
    buffer = criar_planilha_pedido(
        [ITEM_EXEMPLO], "12345", ajustados_por_estoque=[True]
    )
    ws = load_workbook(buffer).active

    for coluna in range(1, len(CABECALHO) + 1):
        assert ws.cell(row=2, column=coluna).fill.fgColor.rgb == "FF92CDDC"


def test_criar_planilha_faltas_pinta_azul_quando_ajustado_por_estoque():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 12}
    validacoes = [{**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 10}]

    buffer = criar_planilha_faltas("123456", [item], validacoes)
    ws = load_workbook(buffer).active

    for coluna in range(1, len(CABECALHO_FALTAS) + 1):
        assert ws.cell(row=2, column=coluna).fill.fgColor.rgb == "FF92CDDC"
    assert ws.cell(row=2, column=14).value == (
        "Estoque insuficiente - exportado 10 de 12 solicitado(s) (100% do estoque disponível)"
    )


def test_criar_planilha_faltas_largura_das_colunas_segue_o_cabecalho():
    buffer = criar_planilha_faltas(
        "123456",
        [ITEM_EXEMPLO],
        [{"encontrado": True, "ativo": False, "estoque": 0, "descricao": "x", "preco_unitario": 1.0}],
    )
    ws = load_workbook(buffer).active

    for indice, titulo in enumerate(CABECALHO_FALTAS, start=1):
        letra = ws.cell(row=1, column=indice).column_letter
        assert ws.column_dimensions[letra].width == len(titulo) + 2


def test_criar_planilha_faltas_gera_campos_e_critica():
    # preco_unitario (8.0) <= preco_pedido do ITEM_EXEMPLO (9.5) de propósito,
    # pra não disparar também a regra de divergência de preço — esse teste
    # foca só em inativo/sem estoque. A combinação tem teste dedicado abaixo.
    validacoes = [
        {
            "encontrado": True,
            "ativo": False,
            "estoque": 0,
            "descricao": "Produto inativo",
            "preco_unitario": 8.0,
            "ean": "7891234567890",
        }
    ]
    buffer = criar_planilha_faltas("123456", [ITEM_EXEMPLO], validacoes)
    ws = load_workbook(buffer).active

    assert [cell.value for cell in ws[1]] == CABECALHO_FALTAS
    assert [cell.value for cell in ws[2]] == [
        "31838128002287", "123456", "9248", "7891234567890", "0502-ABC123", "Produto inativo", 2, 0, 2, 9.5, 19.0,
        8.0, 16.0, "Item inativo e sem estoque",
    ]


def test_calcular_linhas_critica_mesmos_dados_da_planilha():
    # Regressão do refactor: calcular_linhas_critica precisa devolver
    # exatamente os mesmos valores que antes só existiam dentro de
    # criar_planilha_faltas (mesmo cenário do teste acima).
    validacoes = [
        {
            "encontrado": True,
            "ativo": False,
            "estoque": 0,
            "descricao": "Produto inativo",
            "preco_unitario": 8.0,
            "ean": "7891234567890",
        }
    ]
    linhas = calcular_linhas_critica("123456", [ITEM_EXEMPLO], validacoes)

    assert len(linhas) == 1
    assert linhas[0] == {
        "cnpj": "31838128002287",
        "numero_pedido": "123456",
        "codigo_acrus": "9248",
        "ean": "7891234567890",
        "codigo_produto": "0502-ABC123",
        "descricao": "Produto inativo",
        "quantidade_pedida": 2,
        "quantidade_atendida": 0,
        "quantidade": 2,
        "preco_pedido": 9.5,
        "valor_total_pedido": 19.0,
        "preco_tabela": 8.0,
        "valor_total_tabela": 16.0,
        "critica": "Item inativo e sem estoque",
        "mantido_por_divergencia": False,
        "ajustado_por_estoque": False,
    }


def test_calcular_linhas_critica_ajustado_por_estoque_quantidade_e_a_falta():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 12}
    validacoes = [{**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 10}]

    linhas = calcular_linhas_critica("123456", [item], validacoes)

    assert len(linhas) == 1
    linha = linhas[0]
    assert linha["quantidade_pedida"] == 12
    assert linha["quantidade_atendida"] == 10  # floor(10 * 1.0)
    assert linha["quantidade"] == 2  # falta = pedida - atendida
    assert linha["ajustado_por_estoque"] is True


def test_calcular_linhas_critica_mantido_por_divergencia_falta_zero_mas_valor_e_cheio():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacoes = [{**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}]

    linhas = calcular_linhas_critica("123456", [item], validacoes, manter_divergencia_preco=True)

    assert len(linhas) == 1
    linha = linhas[0]
    assert linha["quantidade_pedida"] == item["quantidade"]
    assert linha["quantidade_atendida"] == item["quantidade"]
    assert linha["quantidade"] == 0  # falta = pedida - atendida: 100% entregue
    # Valor Total Pedido/Tabela continuam no valor CHEIO do pedido (não no
    # da Falta, que é 0) — ver comentário em calcular_linhas_critica.
    assert linha["valor_total_pedido"] == pytest.approx(item["quantidade"] * 9.0)
    assert linha["valor_total_tabela"] == pytest.approx(item["quantidade"] * 10.0)
    assert linha["mantido_por_divergencia"] is True
    assert linha["ajustado_por_estoque"] is False


def test_calcular_linhas_critica_corte_total_quantidade_atendida_zero():
    validacoes = [
        {"encontrado": True, "ativo": False, "estoque": 0, "descricao": "x", "preco_unitario": 1.0}
    ]

    linhas = calcular_linhas_critica("123456", [ITEM_EXEMPLO], validacoes)

    assert len(linhas) == 1
    linha = linhas[0]
    assert linha["quantidade_pedida"] == ITEM_EXEMPLO["quantidade"]
    assert linha["quantidade_atendida"] == 0
    assert linha["quantidade"] == ITEM_EXEMPLO["quantidade"]  # inalterada: falta = tudo


def test_criar_planilha_faltas_usa_preco_de_tabela_normalizado_por_embalagem():
    # Produto sem UN (só DZ=12) e inativo, pra garantir uma falta sem
    # depender da própria divergência de preço: "Preço de Tabela"/"Valor
    # Total de Tabela" devem usar o preço JÁ normalizado por unidade
    # (65.40/12=5.45), não o bruto do cadastro.
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.5, "quantidade": 72}
    validacoes = [
        {
            "encontrado": True,
            "ativo": False,
            "estoque": 100,
            "descricao": "Produto sem UN",
            "preco_unitario": 65.40,
            "ean": "7891234567890",
            "embalagens": [{"tipo_embalagem": "DZ", "fator_conversao": 12}],
        }
    ]
    buffer = criar_planilha_faltas("123456", [item], validacoes)
    ws = load_workbook(buffer).active

    linha = [cell.value for cell in ws[2]]
    assert linha[11] == pytest.approx(5.45)  # Preço de Tabela
    assert linha[12] == pytest.approx(72 * 5.45)  # Valor Total de Tabela


def test_criar_planilha_faltas_valor_total_none_quando_sem_preco():
    validacoes = [
        {
            "encontrado": True,
            "ativo": False,
            "estoque": 0,
            "descricao": "Produto sem preco",
            "preco_unitario": None,
        }
    ]
    buffer = criar_planilha_faltas("123456", [ITEM_EXEMPLO], validacoes)
    ws = load_workbook(buffer).active

    linha = [cell.value for cell in ws[2]]
    assert linha[0] == "31838128002287"  # CNPJ
    assert linha[2] == "9248"  # Cód. Acrus
    assert linha[3] is None  # EAN (não veio na validação; openpyxl grava "" como célula vazia)
    assert linha[8] == 2  # Quantidade em Falta
    assert linha[9] == 9.5  # Preço do Pedido
    assert linha[10] == 19.0  # Valor Total Pedido (preço do pedido disponível)
    assert linha[11] is None  # Preço de Tabela
    assert linha[12] is None  # Valor Total de Tabela


def test_criar_planilha_faltas_valor_total_pedido_none_quando_sem_preco_pedido():
    item_sem_preco_pedido = {**ITEM_EXEMPLO, "preco_pedido": None}
    validacoes = [
        {
            "encontrado": True,
            "ativo": False,
            "estoque": 0,
            "descricao": "Produto sem preco no pedido",
            "preco_unitario": 12.5,
        }
    ]
    buffer = criar_planilha_faltas("123456", [item_sem_preco_pedido], validacoes)
    ws = load_workbook(buffer).active

    linha = [cell.value for cell in ws[2]]
    assert linha[9] is None  # Preço do Pedido
    assert linha[10] is None  # Valor Total Pedido
    assert linha[11] == 12.5  # Preço de Tabela
    assert linha[12] == 25.0  # Valor Total de Tabela


def test_criar_planilha_faltas_pinta_amarelo_quando_mantido_por_divergencia():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacoes = [{**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}]

    buffer = criar_planilha_faltas("123456", [item], validacoes, manter_divergencia_preco=True)
    ws = load_workbook(buffer).active

    assert ws.max_row == 2  # item continua aparecendo, como registro
    for coluna in range(1, len(CABECALHO_FALTAS) + 1):
        assert ws.cell(row=2, column=coluna).fill.fgColor.rgb == "FFFFF200"


def test_criar_planilha_faltas_sem_manter_divergencia_preco_nao_pinta():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacoes = [{**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}]

    buffer = criar_planilha_faltas("123456", [item], validacoes)
    ws = load_workbook(buffer).active

    assert ws.cell(row=2, column=1).fill.fgColor.rgb in (None, "00000000")


# ------------------------------------------------------------
# avaliar_falta
# ------------------------------------------------------------
VALIDACAO_ATIVA_COM_ESTOQUE = {
    "encontrado": True,
    "ativo": True,
    "estoque": 100,
    "descricao": "Produto ok",
    "preco_unitario": 10.0,
}


def test_avaliar_falta_nao_encontrado_nunca_e_falta():
    item = {**ITEM_EXEMPLO, "preco_pedido": 1.0}  # preço bem menor, mas não importa: não encontrado
    validacao = {"encontrado": False, "ativo": None, "estoque": None, "preco_unitario": None}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_sem_nenhuma_condicao():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0}
    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, VALIDACAO_ATIVA_COM_ESTOQUE)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_quantidade_zero_e_falta():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 0}
    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, VALIDACAO_ATIVA_COM_ESTOQUE)

    assert eh_falta is True
    assert critica == "Quantidade inválida (0)"


def test_avaliar_falta_quantidade_negativa_e_falta():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": -3}
    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, VALIDACAO_ATIVA_COM_ESTOQUE)

    assert eh_falta is True
    assert "Quantidade inválida (-3)" in critica


def test_avaliar_falta_quantidade_invalida_bloqueia_manter_divergencia_preco():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0, "quantidade": 0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(item, validacao, manter_divergencia_preco=True)

    assert eh_falta is True
    assert mantido is False


def test_avaliar_falta_preco_pedido_menor_que_tabela():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == "Divergência de preço - Preço de tabela, maior que o preço do cliente"


def test_avaliar_falta_preco_pedido_igual_ao_de_tabela_nao_e_divergencia():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_preco_igual_mas_com_ruido_de_ponto_flutuante_nao_e_divergencia():
    # Regressão real: produto 0502-ME0001751, "Valor Unitário" 49,80 / Emb
    # 12 (ver extrair_itens_de_pdf) dá 4.1499999999999995 em ponto
    # flutuante, não 4.15 — estritamente MENOR que o preco_unitario do
    # cadastro (4.15), mas são o mesmo valor em reais (ambos R$ 4,15).
    # Sem arredondar pra centavos antes de comparar, isso virava uma
    # falsa divergência de preço.
    item = {**ITEM_EXEMPLO, "preco_pedido": 49.80 / 12}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 4.15}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_diferenca_real_abaixo_do_centavo_ainda_e_detectada():
    # A tolerância é só pra ruído de ponto flutuante, não pra esconder uma
    # diferença real — mesmo pequena, diferença de centavo continua sendo
    # detectada.
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.99}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.00}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == "Divergência de preço - Preço de tabela, maior que o preço do cliente"


# ------------------------------------------------------------
# extrair_itens_de_pdf — relatório "PEDIDO DE COMPRAS" (Consinco), fixture
# real de 17 páginas / 8 pedidos / 121 itens no total.
# ------------------------------------------------------------
def _conteudo_pdf_exemplo() -> bytes:
    return (FIXTURES_DIR / "pedido_exemplo_1.pdf").read_bytes()


def test_extrair_itens_de_pdf_encontra_todos_os_pedidos():
    pedidos = extrair_itens_de_pdf(_conteudo_pdf_exemplo(), "pedido_exemplo_1.pdf")

    numeros = [numero for numero, _cnpj, _razao_social, _data_emissao, _itens in pedidos]
    assert numeros == [
        "8779731", "8779732", "8779733", "8779734",
        "8779735", "8779736", "8779737", "8779738",
    ]


def test_extrair_itens_de_pdf_total_de_itens():
    pedidos = extrair_itens_de_pdf(_conteudo_pdf_exemplo(), "pedido_exemplo_1.pdf")

    total_itens = sum(len(itens) for _numero, _cnpj, _razao_social, _data_emissao, itens in pedidos)
    assert total_itens == 121


def test_extrair_itens_de_pdf_cnpj_vem_do_cliente_nao_do_fornecedor():
    # O CNPJ do Fornecedor (22.417.427/0001-22) aparece antes, na mesma
    # linha do cabeçalho — não pode vazar como se fosse o cliente.
    pedidos = extrair_itens_de_pdf(_conteudo_pdf_exemplo(), "pedido_exemplo_1.pdf")

    numero, cnpj_cliente, razao_social, data_emissao, itens = pedidos[0]
    assert numero == "8779731"
    assert cnpj_cliente == "31838128001205"
    assert "22417427" not in cnpj_cliente
    assert len(itens) == 8
    assert razao_social == "DISTRIBUICAO DE ALIMENTOS VANGUARDA CARVALHO SUPER - S SEBASTIAO"
    assert data_emissao == "30/10/2026"


def test_extrair_itens_de_pdf_quantidade_e_preco_calculados_a_partir_do_emb():
    # Regra confirmada pelo usuário: quantidade = Emb (número em frente ao
    # tipo de embalagem) x Quantidade do PDF (número de caixas pedidas).
    # Preço = "Valor Unitário" do PDF (preço da caixa) dividido só por Emb
    # (não pela quantidade total), pra virar preço por unidade individual
    # (comparável com o cadastro). Esse item específico tem Quantidade do
    # PDF = 1, então quantidade = Emb de qualquer jeito — o teste abaixo
    # (test_..._quantidade_multiplica_emb_pela_quantidade_do_pdf) cobre o
    # caso em que isso faz diferença de verdade.
    pedidos = extrair_itens_de_pdf(_conteudo_pdf_exemplo(), "pedido_exemplo_1.pdf")

    _numero, _cnpj, _razao_social, _data_emissao, itens = pedidos[0]
    item = next(i for i in itens if i["referencia"] == "ME0776572")

    assert item["quantidade"] == 144
    assert item["preco_pedido"] == pytest.approx(796.32 / 144)
    assert item["produto"] == "0502-ME0776572"
    assert item["ean"] == ""


def test_extrair_itens_de_pdf_quantidade_multiplica_emb_pela_quantidade_do_pdf():
    # Regressão: pedido 8779732, item ME0776574, tem "Emb"=144 e
    # "Quantidade" do PDF = 2,00 (2 caixas de 144 unidades) — a
    # quantidade exportada precisa ser 288 (144 x 2), não 144. Confere
    # com o Valor Item do PDF (2.666,88): quantidade x preco_pedido só
    # bate assim (288 x (1333.44/144) = 2666.88).
    pedidos = extrair_itens_de_pdf(_conteudo_pdf_exemplo(), "pedido_exemplo_1.pdf")

    _numero, _cnpj, _razao_social, _data_emissao, itens = next(p for p in pedidos if p[0] == "8779732")
    item = next(i for i in itens if i["referencia"] == "ME0776574")

    assert item["quantidade"] == 288
    assert item["preco_pedido"] == pytest.approx(1333.44 / 144)
    assert item["quantidade"] * item["preco_pedido"] == pytest.approx(2666.88)


def test_re_pdf_bloco_numerico_reconhece_tipos_alem_de_cx():
    # Regressão: um pedido PDF real de 54 páginas tinha um item vendido em
    # "UN" (não "CX") — a regex só reconhecia "CX", então o bloco numérico
    # desse item não casava, desalinhando a contagem referência/bloco (e
    # corrompendo o pareamento por ORDEM de todo item seguinte na mesma
    # página, mesmo quando a contagem total empatava por coincidência).
    # "FR" (frasco) é a mesma regressão, vista num pedido real de
    # perfumaria/cosméticos (ex.: "LEITE COLONIA 100 ML").
    for tipo in ("CX", "UN", "CT", "DZ", "FD", "FR"):
        texto = f"PRODUTO TESTE - {tipo} 12 1,00 10,0000 10,00 10,00 0,00"
        assert RE_PDF_BLOCO_NUMERICO.search(texto), f"não casou pra tipo {tipo}"


def test_extrair_itens_de_pdf_item_vendido_em_un_nao_desalinha_contagem():
    # Mesma estrutura real (descrição - TIPO qtd_emb qtde valor_unit
    # valor_item ... \n REF: MEXXXXX), com um item em "UN" no meio de
    # itens em "CX" — refs e blocos precisam continuar em quantidades
    # iguais, senão extrair_itens_de_pdf recusa o pedido inteiro.
    secao = (
        "111COND TESTE A - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000001\n"
        "222PROD VENDIDO POR UNIDADE - UN 1 2,00 12,0900 24,18 24,18 0,00\n"
        "REF: ME0000002\n"
        "333COND TESTE B - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000003\n"
    )

    refs = RE_PDF_REF.findall(secao)
    blocos = RE_PDF_BLOCO_NUMERICO.findall(secao)

    assert len(refs) == len(blocos) == 3
    assert blocos[1][0] == "1"  # Emb do item em UN


def test_extrair_itens_de_pdf_item_vendido_em_fr_nao_desalinha_contagem():
    # Mesma regressão do teste acima, pro tipo "FR" (frasco) — caso real
    # visto num pedido de perfumaria/cosméticos (ex.: "LEITE COLONIA").
    secao = (
        "111COND TESTE A - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000001\n"
        "222LEITE COLONIA 100 ML - REF: FR 6 2,00 24,9000 49,80 49,80 0,00\n"
        "ME0000002\n"
        "333COND TESTE B - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000003\n"
    )

    refs = RE_PDF_REF.findall(secao)
    blocos = RE_PDF_BLOCO_NUMERICO.findall(secao)

    assert len(refs) == len(blocos) == 3
    assert blocos[1][0] == "6"  # Emb do item em FR


def test_extrair_itens_de_pdf_item_vendido_em_dp_nao_desalinha_contagem():
    # Mesma regressão dos dois testes acima, pro tipo "DP" (display) — caso
    # real visto num pedido de 39 páginas (marca Loréal).
    secao = (
        "111COND TESTE A - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000001\n"
        "222TINT DISPLAY TESTE - REF: DP 6 1,00 50,0000 50,00 50,00 0,00\n"
        "ME0000002\n"
        "333COND TESTE B - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000003\n"
    )

    refs = RE_PDF_REF.findall(secao)
    blocos = RE_PDF_BLOCO_NUMERICO.findall(secao)

    assert len(refs) == len(blocos) == 3
    assert blocos[1][0] == "6"  # Emb do item em DP


def test_desmembrar_bloco_numerico_acha_valor_unitario_mesmo_com_qtd_canc_preenchida():
    # Caso real (pedido da marca Coty, PDF diferente do da Loréal): a
    # coluna "Qtd.Canc." vem preenchida com "0,00" em vez de em branco —
    # pegar sempre os 2 números seguintes à Quantidade por posição fixa
    # lia "Qtd.Canc." como se fosse "Valor Unitário" e zerava o preço do
    # item inteiro (0,00 / Emb = 0,00). A função acha o par certo pela
    # relação valor_unitario × quantidade ≈ valor_item.
    secao = "111COL BODY SPLASH 200ML - REF: CX 6 6,00 0,00 146,3400 878,04 878,04 0,00 0,00\nME0761882\n"
    bloco = next(RE_PDF_BLOCO_NUMERICO.finditer(secao))

    emb, qtde, valor_unit, valor_item = _desmembrar_bloco_numerico(bloco)

    assert emb == "6"
    assert qtde == "6,00"
    assert valor_unit == "146,3400"
    assert valor_item == "878,04"


def test_desmembrar_bloco_numerico_sem_qtd_canc_usa_posicao_normal():
    # Mesmo pedido da Loréal usado nos testes acima, sem a coluna extra —
    # garante que o caminho "feliz" (sem Qtd.Canc.) continua funcionando.
    secao = "111COND TESTE A - CX 12 1,00 181,8000 181,80 181,80 0,00\nREF: ME0000001\n"
    bloco = next(RE_PDF_BLOCO_NUMERICO.finditer(secao))

    emb, qtde, valor_unit, valor_item = _desmembrar_bloco_numerico(bloco)

    assert emb == "12"
    assert qtde == "1,00"
    assert valor_unit == "181,8000"
    assert valor_item == "181,80"


def test_referencias_por_item_pdf_aceita_referencia_sem_prefixo_me():
    # Caso real (mesmo pedido de 39 páginas, Loréal): um item vem com
    # código só numérico em vez do formato "ME" + dígitos (ex.: "REF:
    # 30162"). normalizar_referencia não acrescenta o prefixo "ME" nesse
    # caso (não tem como ter certeza de que é esse o código pretendido) —
    # o item some na validação como "não encontrado", mas sem desalinhar
    # por ordem a referência dos itens seguintes.
    secao = (
        "111COND TESTE A - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000001\n"
        "222PROD SEM REF ME - CX 6 1,00 50,0000 50,00 50,00 0,00\n"
        "REF: 30162\n"
        "333COND TESTE B - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000003\n"
    )

    blocos = list(RE_PDF_BLOCO_NUMERICO.finditer(secao))
    refs = _referencias_por_item_pdf(secao, blocos)

    assert refs == ["ME0000001", "30162", "ME0000003"]


def test_referencias_por_item_pdf_aceita_referencia_antes_do_bloco_sem_continuacao():
    # Caso real (último item do pedido 9180581, PDF de 39 páginas, Loréal):
    # quando o item é o ÚLTIMO da seção (sem nenhuma linha de continuação
    # depois do bloco) e a referência cabe inteira ANTES do bloco, na
    # mesma linha da descrição (ex.: "...- REF: ME0766700 CX 6 1,00..."),
    # a janela depois do bloco fica vazia — precisa cair pro texto ANTES
    # do bloco pra não perder a referência.
    secao = (
        "111COND TESTE A - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000001\n"
        "222PROD ULTIMO DA SECAO - REF: ME0000002 CX 6 1,00 50,0000 50,00 50,00 0,00\n"
    )

    blocos = list(RE_PDF_BLOCO_NUMERICO.finditer(secao))
    refs = _referencias_por_item_pdf(secao, blocos)

    assert refs == ["ME0000001", "ME0000002"]


def test_referencias_por_item_pdf_aceita_item_sem_referencia_nenhuma():
    # Caso real (mesmo pedido de 39 páginas): um item não tem NENHUMA
    # referência na seção (nem "ME...", nem numérica) — vira referência
    # vazia só nesse item (vai pra "não encontrado" na validação), sem
    # travar o pareamento dos itens seguintes.
    secao = (
        "111COND TESTE A - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000001\n"
        "222PROD SEM REF NENHUMA - CX 6 1,00 50,0000 50,00 50,00 0,00\n"
        "333COND TESTE B - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000003\n"
    )

    blocos = list(RE_PDF_BLOCO_NUMERICO.finditer(secao))
    refs = _referencias_por_item_pdf(secao, blocos)

    assert refs == ["ME0000001", "", "ME0000003"]


def test_codigos_cliente_por_item_pdf_extrai_a_coluna_seq():
    # O código do cliente (coluna "Seq" do PDF) fica colado no início da
    # descrição, na MESMA linha onde o bloco numérico começa — diferente
    # da referência, que pode cair antes ou depois do bloco (ver
    # _referencias_por_item_pdf acima).
    secao = (
        "1111COND TESTE A - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000001\n"
        "2222PROD SEM REF ME - CX 6 1,00 50,0000 50,00 50,00 0,00\n"
        "REF: 30162\n"
        "3333COND TESTE B - CX 12 1,00 10,0000 10,00 10,00 0,00\n"
        "REF: ME0000003\n"
    )

    blocos = list(RE_PDF_BLOCO_NUMERICO.finditer(secao))
    codigos = _codigos_cliente_por_item_pdf(secao, blocos)

    assert codigos == ["1111", "2222", "3333"]


def test_extrair_itens_de_pdf_pedido_com_varios_itens():
    pedidos = extrair_itens_de_pdf(_conteudo_pdf_exemplo(), "pedido_exemplo_1.pdf")

    pedidos_por_numero = {numero: itens for numero, _cnpj, _razao_social, _data_emissao, itens in pedidos}
    assert len(pedidos_por_numero["8779736"]) == 44


def test_parsear_arquivo_pedido_pdf_devolve_lista_de_pedidos():
    resultado = parsear_arquivo_pedido("pedido_exemplo_1.pdf", _conteudo_pdf_exemplo())

    assert resultado["ok"] is True
    assert len(resultado["pedidos"]) == 8
    assert resultado["pedidos"][0]["numero_pedido"] == "8779731"
    assert resultado["pedidos"][0]["cnpj_cliente"] == "31838128001205"
    assert resultado["pedidos"][0]["razao_social"] == "DISTRIBUICAO DE ALIMENTOS VANGUARDA CARVALHO SUPER - S SEBASTIAO"
    assert resultado["pedidos"][0]["data_emissao"] == "30/10/2026"
    assert resultado["pedidos"][0]["valor_total_pedido"] == pytest.approx(2373.96)


def test_parsear_arquivo_pedido_email_continua_devolvendo_lista_de_um():
    conteudo = _montar_eml_com_item("Ref:ME0006867")
    resultado = parsear_arquivo_pedido("teste.eml", conteudo)

    assert resultado["ok"] is True
    assert len(resultado["pedidos"]) == 1
    assert resultado["pedidos"][0]["cnpj_cliente"]


def test_parsear_arquivo_pedido_pdf_invalido_devolve_erro():
    resultado = parsear_arquivo_pedido("invalido.pdf", b"nao e um pdf de verdade")

    assert resultado["ok"] is False
    assert resultado["erro"]


def test_avaliar_falta_preco_pedido_maior_que_tabela_nao_e_divergencia():
    item = {**ITEM_EXEMPLO, "preco_pedido": 15.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_combina_inativo_e_divergencia_com_barra():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacao = {
        "encontrado": True,
        "ativo": False,
        "estoque": 100,
        "preco_unitario": 10.0,
    }

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == "Item inativo / Divergência de preço - Preço de tabela, maior que o preço do cliente"


def test_avaliar_falta_combina_as_tres_condicoes():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacao = {
        "encontrado": True,
        "ativo": False,
        "estoque": 0,
        "preco_unitario": 10.0,
    }

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == (
        "Item inativo e sem estoque / Divergência de preço - Preço de tabela, maior que o preço do cliente"
    )


def test_avaliar_falta_quantidade_maior_que_estoque_e_falta():
    # ITEM_EXEMPLO pede quantidade=2, estoque disponível=1 -> insuficiente.
    # Com a regra de 100% (ver PROPORCAO_EXPORTACAO_ESTOQUE_PARCIAL), isso já
    # é suficiente pra ajustar e exportar o 1 disponível — ver também
    # test_avaliar_falta_estoque_parcial_ajusta_quantidade.
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 1}

    eh_falta, critica, _mantido, qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert qtd_ajustada == 1
    assert critica == (
        "Estoque insuficiente - exportado 1 de 2 solicitado(s) (100% do estoque disponível)"
    )


def test_avaliar_falta_quantidade_igual_ao_estoque_nao_e_falta():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 5}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 5}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_combina_inativo_e_estoque_insuficiente():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "ativo": False, "estoque": 1}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == "Item inativo / Estoque insuficiente"


def test_avaliar_falta_sem_estoque_nao_duplica_com_estoque_insuficiente():
    # estoque zero já é "Sem estoque"; não deve também disparar "Estoque insuficiente".
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 0}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == "Sem estoque"


# ------------------------------------------------------------
# avaliar_falta: quantidade_ajustada (estoque parcial — exporta 100% do
# estoque disponível em vez de cortar o item inteiro)
# ------------------------------------------------------------
def test_avaliar_falta_estoque_parcial_ajusta_quantidade():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 12}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 10}

    eh_falta, critica, mantido, quantidade_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert mantido is False
    assert quantidade_ajustada == 10  # floor(10 * 1.0) = 10
    assert critica == (
        "Estoque insuficiente - exportado 10 de 12 solicitado(s) (100% do estoque disponível)"
    )


def test_avaliar_falta_estoque_parcial_nao_ajusta_quando_resultado_seria_zero():
    # ITEM_EXEMPLO pede quantidade=2, estoque fracionário abaixo de 1 unidade
    # -> floor(0.5 * 1.0) = 0, nada físico pra exportar — cai no
    # comportamento antigo (corte total). Com 100%, só estoque fracionário
    # menor que 1 produz esse caso (qualquer estoque inteiro >=1 já teria
    # algo pra exportar).
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 0.5}

    eh_falta, critica, _mantido, quantidade_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert quantidade_ajustada is None
    assert critica == "Estoque insuficiente"


def test_avaliar_falta_estoque_parcial_nao_ajusta_quando_tambem_inativo():
    # Inativo é um bloqueio mais forte (produto nem pode ser vendido) —
    # continua cortando o item inteiro, sem ajuste de quantidade.
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 12}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "ativo": False, "estoque": 10}

    eh_falta, critica, _mantido, quantidade_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert quantidade_ajustada is None
    assert critica == "Item inativo / Estoque insuficiente"


def test_avaliar_falta_estoque_parcial_nao_ajusta_quando_embalagem_minima_nao_fecha():
    # Produto não vende em UN e nem a quantidade ajustada fecharia a menor
    # embalagem cadastrada — a crítica de embalagem bloqueia o ajuste,
    # mesmo critério de exclusividade de manter_divergencia_preco.
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 12}
    validacao = {
        **VALIDACAO_ATIVA_COM_ESTOQUE,
        "estoque": 10,
        "embalagens": [{"tipo_embalagem": "DZ", "fator_conversao": 24}],
    }

    eh_falta, critica, _mantido, quantidade_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert quantidade_ajustada is None
    assert "Estoque insuficiente para fechar embalagem mínima" in critica


def test_avaliar_falta_estoque_parcial_com_divergencia_preco_ajusta_e_combina_criticas():
    # Estoque insuficiente e divergência de preço são independentes — o
    # item é ajustado E a Crítica registra os dois motivos juntos.
    # manter_divergencia_preco não tem efeito aqui (só vale quando
    # divergência é a ÚNICA crítica).
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0, "quantidade": 12}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "estoque": 10, "preco_unitario": 10.0}

    eh_falta, critica, mantido, quantidade_ajustada = avaliar_falta(
        item, validacao, manter_divergencia_preco=True
    )

    assert eh_falta is True
    assert mantido is False
    assert quantidade_ajustada == 10
    assert critica == (
        "Estoque insuficiente - exportado 10 de 12 solicitado(s) (100% do estoque disponível) / "
        "Divergência de preço - Preço de tabela, maior que o preço do cliente"
    )


def test_avaliar_falta_sem_preco_pedido_nao_avalia_divergencia():
    item = {**ITEM_EXEMPLO, "preco_pedido": None}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 999.0}

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


# ------------------------------------------------------------
# avaliar_falta: manter_divergencia_preco
# ------------------------------------------------------------
def test_avaliar_falta_manter_divergencia_preco_false_por_padrao():
    # Sem passar o parâmetro, o comportamento é o de sempre: corta.
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert mantido is False


def test_avaliar_falta_manter_divergencia_preco_true_quando_unica_critica():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacao = {**VALIDACAO_ATIVA_COM_ESTOQUE, "preco_unitario": 10.0}

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(item, validacao, manter_divergencia_preco=True)

    assert eh_falta is True
    assert critica == "Divergência de preço - Preço de tabela, maior que o preço do cliente"
    assert mantido is True


def test_avaliar_falta_manter_divergencia_preco_nao_se_aplica_junto_com_inativo():
    # Mesmo com manter_divergencia_preco=True, se o item também está inativo,
    # a opção não evita o corte — só vale quando divergência é a ÚNICA crítica.
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacao = {
        "encontrado": True,
        "ativo": False,
        "estoque": 100,
        "preco_unitario": 10.0,
    }

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(item, validacao, manter_divergencia_preco=True)

    assert eh_falta is True
    assert critica == "Item inativo / Divergência de preço - Preço de tabela, maior que o preço do cliente"
    assert mantido is False


def test_avaliar_falta_manter_divergencia_preco_nao_se_aplica_junto_com_sem_estoque():
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0}
    validacao = {
        "encontrado": True,
        "ativo": True,
        "estoque": 0,
        "preco_unitario": 10.0,
    }

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(item, validacao, manter_divergencia_preco=True)

    assert eh_falta is True
    assert mantido is False


def test_avaliar_falta_manter_divergencia_preco_sem_divergencia_nao_marca_mantido():
    # manter_divergencia_preco=True não faz nada quando não há divergência
    # (nem qualquer outra crítica) — item simplesmente não é falta.
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0}

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(
        item, VALIDACAO_ATIVA_COM_ESTOQUE, manter_divergencia_preco=True
    )

    assert eh_falta is False
    assert mantido is False


# ------------------------------------------------------------
# escolher_embalagem_exportacao
# ------------------------------------------------------------
def test_escolher_embalagem_quantidade_none_retorna_un_sem_critica():
    emb, qtde, critica = escolher_embalagem_exportacao(
        None, 100, [{"tipo_embalagem": "CX", "fator_conversao": 72}]
    )

    assert (emb, qtde, critica) == ("UN", None, None)


def test_escolher_embalagem_sem_embalagens_cadastradas_mantem_un():
    emb, qtde, critica = escolher_embalagem_exportacao(5, 100, [])

    assert (emb, qtde, critica) == ("UN", 5, None)


def test_escolher_embalagem_un_com_fator_zero_ainda_conta_como_tem_un():
    # Regressão: fator_conversao=0 numa linha UN é "falsy" em Python — não
    # pode fazer o código achar que o produto NÃO vende em UN e converter
    # o pedido pra uma embalagem empacotada por engano.
    embalagens = [
        {"tipo_embalagem": "UN", "fator_conversao": 0},
        {"tipo_embalagem": "CX", "fator_conversao": 6},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("UN", 72, None)


def test_escolher_embalagem_ignora_embalagem_nao_un_com_fator_zero():
    # Uma embalagem não-UN com fator 0 (dado corrompido) não participa das
    # contas — nem é escolhida, nem causa ZeroDivisionError.
    embalagens = [
        {"tipo_embalagem": "DZ", "fator_conversao": 0},
        {"tipo_embalagem": "CX", "fator_conversao": 6},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("CX", 12, None)


def test_escolher_embalagem_todas_com_fator_invalido_mantem_un():
    embalagens = [{"tipo_embalagem": "CX", "fator_conversao": 0}]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("UN", 72, None)


def test_escolher_embalagem_com_un_cadastrada_ignora_outras():
    embalagens = [
        {"tipo_embalagem": "CT", "fator_conversao": 6},
        {"tipo_embalagem": "CX", "fator_conversao": 72},
        {"tipo_embalagem": "UN", "fator_conversao": 1},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(5, 100, embalagens)

    assert (emb, qtde, critica) == ("UN", 5, None)


def test_escolher_embalagem_sem_un_usa_a_de_menor_fator_que_divide_exato():
    # DZ=12 e CX=72 fecham exato os 72 pedidos; DZ tem o menor fator -> usa DZ.
    embalagens = [
        {"tipo_embalagem": "CX", "fator_conversao": 72},
        {"tipo_embalagem": "DZ", "fator_conversao": 12},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("DZ", 6, None)


def test_escolher_embalagem_sem_un_usa_a_unica_que_divide_exato():
    # DZ=10 não fecha exato 72; CX=72 fecha -> usa CX mesmo tendo fator maior.
    embalagens = [
        {"tipo_embalagem": "CX", "fator_conversao": 72},
        {"tipo_embalagem": "DZ", "fator_conversao": 10},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("CX", 1, None)


def test_escolher_embalagem_quantidade_menor_que_a_menor_embalagem_e_critica():
    embalagens = [
        {"tipo_embalagem": "CX", "fator_conversao": 72},
        {"tipo_embalagem": "DZ", "fator_conversao": 12},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(5, 1000, embalagens)

    assert emb is None
    assert qtde is None
    assert critica == "Estoque insuficiente para fechar embalagem mínima (DZ=12)"


def test_escolher_embalagem_arredonda_para_cima_quando_estoque_cobre():
    embalagens = [{"tipo_embalagem": "DZ", "fator_conversao": 12}]
    emb, qtde, critica = escolher_embalagem_exportacao(20, 30, embalagens)

    assert (emb, qtde, critica) == ("DZ", 2, None)


def test_escolher_embalagem_arredonda_para_baixo_quando_estoque_nao_cobre():
    embalagens = [{"tipo_embalagem": "DZ", "fator_conversao": 12}]
    emb, qtde, critica = escolher_embalagem_exportacao(20, 20, embalagens)

    assert (emb, qtde, critica) == ("DZ", 1, None)


def test_escolher_embalagem_arredonda_para_baixo_quando_estoque_e_none():
    embalagens = [{"tipo_embalagem": "DZ", "fator_conversao": 12}]
    emb, qtde, critica = escolher_embalagem_exportacao(20, None, embalagens)

    assert (emb, qtde, critica) == ("DZ", 1, None)


def test_escolher_embalagem_cx_so_e_escolhida_por_ultimo_mesmo_com_fator_menor():
    # Caso real de produção (produto 0502-ME0766895): CX=6 e DZ=12, ambas
    # dividindo exato 72. CX tem o MENOR fator, mas "CX" é sempre a última
    # opção na hierarquia — o correto é escolher DZ (fator maior), não CX.
    embalagens = [
        {"tipo_embalagem": "CX", "fator_conversao": 6},
        {"tipo_embalagem": "DZ", "fator_conversao": 12},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("DZ", 6, None)


def test_escolher_embalagem_cx_e_usada_quando_e_a_unica_que_divide_exato():
    embalagens = [
        {"tipo_embalagem": "CX", "fator_conversao": 72},
        {"tipo_embalagem": "DZ", "fator_conversao": 10},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("CX", 1, None)


def test_escolher_embalagem_tipo_nao_previsto_tem_mesma_prioridade_de_dz_ct_fd():
    # Um tipo nunca visto antes (ex.: "PCT") entra no mesmo nível de
    # DZ/CT/FD — só "CX" fica sempre por último.
    embalagens = [
        {"tipo_embalagem": "CX", "fator_conversao": 6},
        {"tipo_embalagem": "PCT", "fator_conversao": 12},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(72, 1000, embalagens)

    assert (emb, qtde, critica) == ("PCT", 6, None)


def test_escolher_embalagem_empate_no_mesmo_nivel_usa_menor_fator():
    # CT e DZ estão no mesmo nível (nenhum é "CX") — entre as duas, ambas
    # dividindo exato, desempata pelo MENOR fator.
    embalagens = [
        {"tipo_embalagem": "CT", "fator_conversao": 6},
        {"tipo_embalagem": "DZ", "fator_conversao": 4},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(24, 1000, embalagens)

    assert (emb, qtde, critica) == ("DZ", 6, None)


def test_escolher_embalagem_prioridade_cede_quando_embalagem_preferida_nao_cabe():
    # Nenhuma divide exato. DZ=12 (nível preferido) não cabe nem um pacote
    # pra quantidade=5; CX=4 (nível inferior) cabe — usa CX, que é a única
    # viável, mesmo sendo a de prioridade mais baixa. Estoque de sobra ->
    # arredonda pra cima: ceil(5/4)=2.
    embalagens = [
        {"tipo_embalagem": "DZ", "fator_conversao": 12},
        {"tipo_embalagem": "CX", "fator_conversao": 4},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(5, 1000, embalagens)

    assert (emb, qtde, critica) == ("CX", 2, None)


def test_escolher_embalagem_critica_cita_o_menor_fator_entre_todas_quando_nenhuma_cabe():
    # Nenhuma embalagem cabe nem um pacote — a crítica deve citar a de
    # MENOR fator entre TODAS (a que exigiria a menor quantidade pra
    # fechar), independente da hierarquia, já que nenhuma é viável mesmo.
    embalagens = [
        {"tipo_embalagem": "DZ", "fator_conversao": 20},
        {"tipo_embalagem": "CX", "fator_conversao": 15},
    ]
    emb, qtde, critica = escolher_embalagem_exportacao(10, 1000, embalagens)

    assert emb is None
    assert qtde is None
    assert critica == "Estoque insuficiente para fechar embalagem mínima (CX=15)"


# ------------------------------------------------------------
# preco_unitario_normalizado
# ------------------------------------------------------------
def test_preco_unitario_normalizado_sem_embalagens_mantem_preco():
    assert preco_unitario_normalizado(10.0, []) == 10.0


def test_preco_unitario_normalizado_un_com_fator_zero_mantem_preco():
    embalagens = [
        {"tipo_embalagem": "UN", "fator_conversao": 0},
        {"tipo_embalagem": "DZ", "fator_conversao": 12},
    ]
    assert preco_unitario_normalizado(7.35, embalagens) == 7.35


def test_preco_unitario_normalizado_todas_com_fator_invalido_mantem_preco():
    embalagens = [{"tipo_embalagem": "CX", "fator_conversao": 0}]
    assert preco_unitario_normalizado(10.0, embalagens) == 10.0


def test_preco_unitario_normalizado_com_un_mantem_preco():
    embalagens = [
        {"tipo_embalagem": "CT", "fator_conversao": 6},
        {"tipo_embalagem": "UN", "fator_conversao": 1},
    ]
    assert preco_unitario_normalizado(7.35, embalagens) == 7.35


def test_preco_unitario_normalizado_sem_un_divide_pela_embalagem_preferida():
    # Caso real de produção (produto 0502-ME0768826): sem UN, CX=6 e DZ=12.
    # O preço do Salesforce (65,40) é o preço da DZ inteira (a preferida na
    # hierarquia, não a CX, mesmo tendo fator menor) — por unidade: 5,45.
    embalagens = [
        {"tipo_embalagem": "CX", "fator_conversao": 6},
        {"tipo_embalagem": "DZ", "fator_conversao": 12},
    ]
    assert preco_unitario_normalizado(65.40, embalagens) == pytest.approx(5.45)


def test_preco_unitario_normalizado_so_cx_disponivel_divide_por_ela():
    embalagens = [{"tipo_embalagem": "CX", "fator_conversao": 6}]
    assert preco_unitario_normalizado(60.0, embalagens) == 10.0


def test_preco_unitario_normalizado_preco_none():
    assert preco_unitario_normalizado(None, [{"tipo_embalagem": "CX", "fator_conversao": 6}]) is None


# ------------------------------------------------------------
# avaliar_falta: preço de tabela normalizado por embalagem (sem UN)
# ------------------------------------------------------------
def test_avaliar_falta_usa_preco_normalizado_para_produto_sem_un():
    # Sem a normalização, 6.02 < 65.40 pareceria divergência — mas o preço
    # de tabela real por unidade é 65.40/12=5.45, e 6.02 >= 5.45: sem falta.
    item = {**ITEM_EXEMPLO, "preco_pedido": 6.02, "quantidade": 72}
    validacao = {
        **VALIDACAO_ATIVA_COM_ESTOQUE,
        "estoque": 1483,
        "preco_unitario": 65.40,
        "embalagens": [
            {"tipo_embalagem": "CX", "fator_conversao": 6},
            {"tipo_embalagem": "DZ", "fator_conversao": 12},
        ],
    }

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_preco_normalizado_ainda_detecta_divergencia_real():
    item = {**ITEM_EXEMPLO, "preco_pedido": 5.0, "quantidade": 72}
    validacao = {
        **VALIDACAO_ATIVA_COM_ESTOQUE,
        "estoque": 1483,
        "preco_unitario": 65.40,
        "embalagens": [
            {"tipo_embalagem": "CX", "fator_conversao": 6},
            {"tipo_embalagem": "DZ", "fator_conversao": 12},
        ],
    }

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == "Divergência de preço - Preço de tabela, maior que o preço do cliente"


# ------------------------------------------------------------
# avaliar_falta: embalagem mínima não fechada
# ------------------------------------------------------------
def test_avaliar_falta_embalagem_minima_nao_fechada_e_falta():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 5}
    validacao = {
        **VALIDACAO_ATIVA_COM_ESTOQUE,
        "embalagens": [{"tipo_embalagem": "DZ", "fator_conversao": 12}],
    }

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is True
    assert critica == "Estoque insuficiente para fechar embalagem mínima (DZ=12)"
    assert mantido is False


def test_avaliar_falta_produto_com_embalagem_que_divide_exato_nao_e_falta_por_isso():
    item = {**ITEM_EXEMPLO, "preco_pedido": 10.0, "quantidade": 72}
    validacao = {
        **VALIDACAO_ATIVA_COM_ESTOQUE,
        "estoque": 1000,
        "embalagens": [{"tipo_embalagem": "CX", "fator_conversao": 72}],
    }

    eh_falta, critica, _mantido, _qtd_ajustada = avaliar_falta(item, validacao)

    assert eh_falta is False
    assert critica is None


def test_avaliar_falta_embalagem_minima_bloqueia_manter_divergencia_preco():
    # Mesmo com manter_divergencia_preco=True, a crítica de embalagem entra em
    # criticas_estoque_status — bloqueia o "manter" como estoque/inativo já fazem.
    # preco_unitario=120 normaliza pra 10 (120/12, fator da única embalagem
    # cadastrada — ver preco_unitario_normalizado) antes de comparar.
    item = {**ITEM_EXEMPLO, "preco_pedido": 9.0, "quantidade": 5}
    validacao = {
        **VALIDACAO_ATIVA_COM_ESTOQUE,
        "preco_unitario": 120.0,
        "embalagens": [{"tipo_embalagem": "DZ", "fator_conversao": 12}],
    }

    eh_falta, critica, mantido, _qtd_ajustada = avaliar_falta(item, validacao, manter_divergencia_preco=True)

    assert eh_falta is True
    assert critica == (
        "Divergência de preço - Preço de tabela, maior que o preço do cliente / "
        "Estoque insuficiente para fechar embalagem mínima (DZ=12)"
    )
    assert mantido is False


# ------------------------------------------------------------
# gerar_nome_arquivo_pedido
# ------------------------------------------------------------
def test_gerar_nome_arquivo_pedido_evita_colisao():
    nomes = set()
    primeiro = gerar_nome_arquivo_pedido("123", "999", nomes)
    segundo = gerar_nome_arquivo_pedido("123", "999", nomes)

    assert primeiro == "Pedido_123_999.xlsx"
    assert segundo == "Pedido_123_999_1.xlsx"
    assert primeiro != segundo


def test_gerar_nome_arquivo_pedido_com_razao_social():
    nome = gerar_nome_arquivo_pedido("8595308", "31838128002287", set(), "CLIENTE EXEMPLO LTDA")
    assert nome == "Pedido_8595308_31838128002287_CLIENTE EXEMPLO LTDA.xlsx"


def test_gerar_nome_arquivo_pedido_sem_razao_social_nao_deixa_underscore_sobrando():
    assert gerar_nome_arquivo_pedido("8595308", "31838128002287", set(), "") == (
        "Pedido_8595308_31838128002287.xlsx"
    )
    assert gerar_nome_arquivo_pedido("8595308", "31838128002287", set()) == (
        "Pedido_8595308_31838128002287.xlsx"
    )


def test_gerar_nome_arquivo_pedido_sanitiza_caracteres_invalidos_do_windows():
    nome = gerar_nome_arquivo_pedido(
        "8595308", "31838128002287", set(), 'VANGUARDA S/A - V22:HOMERO <TESTE>'
    )
    assert nome == "Pedido_8595308_31838128002287_VANGUARDA S A - V22 HOMERO TESTE.xlsx"


def test_gerar_nome_arquivo_pedido_evita_colisao_com_razao_social():
    nomes = set()
    primeiro = gerar_nome_arquivo_pedido("123", "999", nomes, "CLIENTE X")
    segundo = gerar_nome_arquivo_pedido("123", "999", nomes, "CLIENTE X")

    assert primeiro == "Pedido_123_999_CLIENTE X.xlsx"
    assert segundo == "Pedido_123_999_CLIENTE X_1.xlsx"


# ------------------------------------------------------------
# gerar_nome_arquivo_critica
# ------------------------------------------------------------
def test_gerar_nome_arquivo_critica_com_razao_social():
    nome = gerar_nome_arquivo_critica("8595308", "31838128002287", "CLIENTE EXEMPLO LTDA")
    assert nome == "Critica_8595308_31838128002287_CLIENTE EXEMPLO LTDA.xlsx"


def test_gerar_nome_arquivo_critica_sem_razao_social_nao_deixa_underscore_sobrando():
    assert gerar_nome_arquivo_critica("8595308", "31838128002287", "") == (
        "Critica_8595308_31838128002287.xlsx"
    )
    assert gerar_nome_arquivo_critica("8595308", "31838128002287") == (
        "Critica_8595308_31838128002287.xlsx"
    )


def test_gerar_nome_arquivo_critica_sanitiza_caracteres_invalidos_do_windows():
    # Razão social real com "/" (ex.: "S/A") quebraria o caminho no Windows
    # se fosse usada crua — vira espaço, com espaços múltiplos colapsados.
    nome = gerar_nome_arquivo_critica(
        "8595308", "31838128002287", 'VANGUARDA S/A - V22:HOMERO <TESTE>'
    )
    assert nome == "Critica_8595308_31838128002287_VANGUARDA S A - V22 HOMERO TESTE.xlsx"
