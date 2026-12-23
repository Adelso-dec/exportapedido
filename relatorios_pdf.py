"""Geração de PDF para os relatórios (/relatorios) — ver web_app.py.

Isolado num módulo próprio (não em pedido_parser.py, que é sobre parsing
de pedido, não sobre relatórios). Usa reportlab (biblioteca Python pura,
sem dependência nativa — escolha explícita pra empacotar bem com
PyInstaller, ao contrário de alternativas como weasyprint).
"""
from io import BytesIO

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

# Acima dessa quantidade de colunas, retrato fica apertado demais pra
# caber o texto sem cortar — paisagem dá mais espaço horizontal.
COLUNAS_PARA_PAISAGEM = 6

MARGEM = 1.5 * cm
FONTE_CELULA = "Helvetica"
TAMANHO_FONTE_CELULA = 7.5
PADDING_HORIZONTAL_CELULA = 12  # LEFTPADDING + RIGHTPADDING padrão do Table (6pt cada)

# Nenhuma coluna "puxa" a tabela além do que esse tanto de caracteres
# ocuparia — um valor muito mais longo que os outros (ex.: nome de
# arquivo, descrição) quebra em várias linhas dentro da célula em vez de
# alargar a coluna indefinidamente e estourar a página.
LARGURA_MAXIMA_PROPORCIONAL = 42

_ESTILOS = getSampleStyleSheet()
_ESTILO_CABECALHO = ParagraphStyle(
    "CabecalhoTabela", parent=_ESTILOS["Normal"],
    fontName="Helvetica-Bold", fontSize=7.5, leading=9.5, textColor=colors.white,
)
_ESTILO_CELULA = ParagraphStyle(
    "CelulaTabela", parent=_ESTILOS["Normal"], fontName="Helvetica", fontSize=7.5, leading=9.5,
)
_ESTILO_RESUMO_TITULO = ParagraphStyle(
    "ResumoTitulo", parent=_ESTILOS["Normal"], fontName="Helvetica-Bold", fontSize=11, textColor=colors.HexColor("#33094a"),
)
_ESTILO_RESUMO_ROTULO = ParagraphStyle(
    "ResumoRotulo", parent=_ESTILOS["Normal"], fontName="Helvetica", fontSize=9.5,
)
_ESTILO_RESUMO_VALOR = ParagraphStyle(
    "ResumoValor", parent=_ESTILOS["Normal"], fontName="Helvetica-Bold", fontSize=9.5, textColor=colors.HexColor("#33094a"),
)


def _formatar_numero_br(valor: float, casas_decimais: int) -> str:
    """Formata no padrão brasileiro: ponto como separador de milhar,
    vírgula como decimal (ex.: 78638.2 -> "78.638,20") — sem depender do
    módulo `locale` (exigiria "pt_BR" instalado no SO, o que não é
    garantido no Windows do usuário final). Troca de lugar os separadores
    do formato en-US que `f"{valor:,.Nf}"` já produz.
    """
    texto = f"{valor:,.{casas_decimais}f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


def _formatar_celula(valor) -> str:
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return str(valor)
    if isinstance(valor, float):
        return _formatar_numero_br(valor, 2)
    if isinstance(valor, int):
        return _formatar_numero_br(valor, 0)
    return str(valor)


def _coluna_e_somavel(titulo: str, valores: list) -> bool:
    """Decide se uma coluna entra no resumo de subtotais. Preço unitário
    (qualquer coluna com "preço"/"preco" no título) nunca entra — somar
    preços unitários de linhas diferentes não tem significado nenhum.
    As demais colunas numéricas (quantidade, valor total, contagens como
    "Gerou Pedido"/"Gerou Crítica") entram — faz sentido somar todas.
    """
    titulo_lower = titulo.lower()
    if "preç" in titulo_lower or "preco" in titulo_lower:
        return False
    if not valores:
        return False
    return all(isinstance(valor, (int, float)) and not isinstance(valor, bool) for valor in valores)


def _montar_resumo_totais(cabecalho: list[str], linhas: list[list]) -> list[tuple[str, float]]:
    """Subtotais por coluna somável (ver `_coluna_e_somavel`), na mesma
    ordem do cabeçalho — usado pro resumo no final do relatório.
    """
    resumo = []
    for indice, titulo in enumerate(cabecalho):
        valores = [linha[indice] for linha in linhas if indice < len(linha) and linha[indice] is not None]
        if not _coluna_e_somavel(titulo, valores):
            continue
        resumo.append((titulo, sum(valores)))
    return resumo


def _calcular_largura_colunas(cabecalho: list[str], linhas_formatadas: list[list[str]], largura_disponivel: float) -> list[float]:
    """Dá a cada coluna a largura que o texto dela (cabeçalho ou a maior
    linha) realmente precisa, medida de verdade em pontos (`stringWidth`,
    não contagem de caracteres — "Vendedor" e "Descrição" não ocupam o
    mesmo espaço por letra). Colunas curtas (ex.: "Vendedor", "Gerou
    Pedido") não quebram linha à toa só porque alguma OUTRA coluna tem
    texto bem mais longo — o espaço sobrando depois de atender todo mundo
    é que se distribui entre as colunas maiores, proporcionalmente.

    Só quando a soma das necessidades reais excede `largura_disponivel`
    (muitas colunas, como no relatório de Crítica) é que todas encolhem
    proporcionalmente — nesse caso sim, todas quebram linha onde precisar.
    Em qualquer um dos dois casos, a soma devolvida é sempre exatamente
    `largura_disponivel`: a tabela nunca estoura a página.
    """
    largura_maxima_pt = stringWidth("M" * LARGURA_MAXIMA_PROPORCIONAL, FONTE_CELULA, TAMANHO_FONTE_CELULA)

    necessidades = []
    for indice, titulo in enumerate(cabecalho):
        maior = stringWidth(titulo, "Helvetica-Bold", TAMANHO_FONTE_CELULA)
        for linha in linhas_formatadas:
            if indice < len(linha):
                maior = max(maior, stringWidth(linha[indice], FONTE_CELULA, TAMANHO_FONTE_CELULA))
        necessidades.append(min(maior, largura_maxima_pt) + PADDING_HORIZONTAL_CELULA)

    soma_necessidades = sum(necessidades)

    if soma_necessidades <= largura_disponivel:
        # Cabe tudo com folga — cada coluna leva exatamente o que precisa,
        # e o espaço sobrando vai pras colunas maiores (proporcional ao
        # que cada uma já precisava), em vez de ficar margem vazia.
        sobra = largura_disponivel - soma_necessidades
        return [necessidade + (necessidade / soma_necessidades) * sobra for necessidade in necessidades]

    return [(necessidade / soma_necessidades) * largura_disponivel for necessidade in necessidades]


def gerar_pdf_relatorio(titulo: str, cabecalho: list[str], linhas: list[list]) -> BytesIO:
    """Gera um PDF tabular: título + uma tabela com `cabecalho` na primeira
    linha e uma linha por item de `linhas`. Paisagem automática quando há
    muitas colunas (ver `COLUNAS_PARA_PAISAGEM`); largura de cada coluna
    calculada pelo conteúdo (ver `_calcular_largura_colunas`) e texto
    quebrando dentro da célula (Paragraph) — a tabela nunca ultrapassa a
    largura da página, não importa quantas colunas ou o quão longo seja
    o conteúdo de alguma delas.
    """
    tamanho_pagina = landscape(A4) if len(cabecalho) > COLUNAS_PARA_PAISAGEM else A4
    largura_disponivel = tamanho_pagina[0] - 2 * MARGEM

    buffer = BytesIO()
    documento = SimpleDocTemplate(
        buffer,
        pagesize=tamanho_pagina,
        leftMargin=MARGEM,
        rightMargin=MARGEM,
        topMargin=MARGEM,
        bottomMargin=MARGEM,
    )

    elementos = [Paragraph(titulo, _ESTILOS["Title"]), Spacer(1, 0.5 * cm)]

    linhas_formatadas = [[_formatar_celula(valor) for valor in linha] for linha in linhas]
    larguras_colunas = _calcular_largura_colunas(cabecalho, linhas_formatadas, largura_disponivel)

    dados_tabela = [
        [Paragraph(titulo_coluna, _ESTILO_CABECALHO) for titulo_coluna in cabecalho]
    ] + [
        [Paragraph(valor, _ESTILO_CELULA) for valor in linha] for linha in linhas_formatadas
    ]

    tabela = Table(dados_tabela, colWidths=larguras_colunas, repeatRows=1)
    tabela.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#480e65")),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cabce0")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f9f7fd")]),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ])
    )
    elementos.append(tabela)

    resumo = _montar_resumo_totais(cabecalho, linhas)
    if resumo:
        elementos.append(Spacer(1, 0.6 * cm))
        elementos.append(Paragraph("Resumo", _ESTILO_RESUMO_TITULO))
        elementos.append(Spacer(1, 0.2 * cm))

        linhas_resumo = [
            [Paragraph(titulo_coluna, _ESTILO_RESUMO_ROTULO), Paragraph(_formatar_celula(soma), _ESTILO_RESUMO_VALOR)]
            for titulo_coluna, soma in resumo
        ]
        tabela_resumo = Table(linhas_resumo, colWidths=[6 * cm, 4 * cm])
        tabela_resumo.setStyle(
            TableStyle([
                ("LINEBELOW", (0, 0), (-1, -1), 0.4, colors.HexColor("#e6e1f0")),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ])
        )
        elementos.append(tabela_resumo)

    documento.build(elementos)
    buffer.seek(0)
    return buffer
