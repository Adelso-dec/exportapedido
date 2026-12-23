"""Extração de itens de pedido a partir de e-mails (.eml/.msg/.pdf) e geração da planilha.

Módulo compartilhado entre a aplicação web (web_app.py) e o processamento
em lote por pasta (app.py) para evitar duplicação da lógica de parsing.
"""
from io import BytesIO
import math
from pathlib import Path
import re
import tempfile

import extract_msg
import pdfplumber
from bs4 import BeautifulSoup
from email import policy
from email.parser import BytesParser
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

FONTE_ALERTA = Font(color="FFFF0000")
PREENCHIMENTO_DIVERGENCIA_MANTIDA = PatternFill(
    start_color="FFFFF200", end_color="FFFFF200", fill_type="solid"
)
# Cor diferente da divergência de preço mantida (amarelo) — item exportado
# com quantidade reduzida por estoque parcial (ver avaliar_falta), pra não
# misturar visualmente os dois tipos de ajuste na mesma planilha.
PREENCHIMENTO_AJUSTE_ESTOQUE = PatternFill(
    start_color="FF92CDDC", end_color="FF92CDDC", fill_type="solid"
)

# Proporção do estoque disponível exportada no Pedido quando a quantidade
# pedida excede o estoque (decisão de negócio) — ver avaliar_falta. Em 100%,
# "quantidade_ajustada" é sempre igual ao estoque disponível no momento
# (arredondado pra baixo quando fracionário); só fica None (corte total)
# quando não sobra NADA — nem uma unidade — do estoque.
PROPORCAO_EXPORTACAO_ESTOQUE_PARCIAL = 1.0

CABECALHO = [
    "CNPJ",
    "Vendedor",
    "Filial",
    "Tipo",
    "Condição de Pagamento",
    "Produto",
    "Emb",
    "Quantidade",
    "Mensagem Nota Fiscal",
]

CABECALHO_FALTAS = [
    "CNPJ",
    "Número do Pedido",
    "Cód. Acrus",
    "EAN",
    "Código do Produto",
    "Descrição do Produto",
    "Quantidade Pedida",
    "Quantidade Atendida",
    "Quantidade em Falta",
    "Preço do Pedido",
    "Valor Total Pedido",
    "Preço de Tabela",
    "Valor Total de Tabela",
    "Crítica",
]


def obter_html_da_mensagem(conteudo: bytes, nome_arquivo: str) -> str:
    nome_arquivo = nome_arquivo.lower()

    if nome_arquivo.endswith(".eml"):
        msg = BytesParser(policy=policy.default).parsebytes(conteudo)

        for part in msg.walk():
            if part.get_content_type() == "text/html":
                return part.get_content()

        raise ValueError("Não foi encontrado HTML no arquivo .eml.")

    if nome_arquivo.endswith(".msg"):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".msg") as tmp:
            tmp.write(conteudo)
            tmp.flush()
            caminho = tmp.name

        try:
            mensagem = extract_msg.Message(caminho)
            try:
                html = mensagem.htmlBody
                if not html:
                    raise ValueError("Não foi encontrado HTML no arquivo .msg.")
                return html
            finally:
                mensagem.close()
        finally:
            Path(caminho).unlink(missing_ok=True)

    raise ValueError("Tipo de arquivo não suportado.")


def extrair_numero_pedido(texto_email: str) -> str:
    padrao = re.search(r"Número\s*do\s*Pedido\s*:?\s*(\d+)", texto_email, re.IGNORECASE)

    if padrao is None:
        padrao = re.search(r"Pedido\s*[:\-]?\s*(\d+)", texto_email, re.IGNORECASE)

    return padrao.group(1) if padrao else "SEM_NUMERO"


def extrair_cnpj(texto_email: str) -> str:
    """Extrai o CNPJ do CLIENTE do texto achatado do e-mail.

    O e-mail real traz dois CNPJs: o do cliente (bloco "DADOS DA EMPRESA",
    logo no início) e o do fornecedor que está enviando o pedido (bloco
    que começa com "Fornecedor:", mais adiante) — nessa ordem, confirmado
    nos .msg reais usados como fixture (mesma lógica já aplicada ao
    caminho PDF, ver `RE_PDF_LINHA_CNPJS`: "o CNPJ do Fornecedor aparece
    antes... e NÃO é o cliente" — aqui é o inverso, o fornecedor vem
    DEPOIS, mas o princípio é o mesmo: não pegar o CNPJ errado só por ser
    o primeiro a aparecer no texto).

    Só considera ocorrências de "CNPJ" que vêm ANTES do marcador
    "Fornecedor:" no texto. Quando esse marcador não existir (template
    diferente, sem bloco de fornecedor), cai no comportamento de sempre —
    a primeira ocorrência de "CNPJ" no texto inteiro.
    """
    pos_fornecedor = texto_email.find("Fornecedor:")
    primeiro_match = None

    for match in re.finditer(r"CNPJ\s*:?\s*([0-9.\-/]+)", texto_email, re.IGNORECASE):
        if primeiro_match is None:
            primeiro_match = match
        if pos_fornecedor == -1 or match.start() < pos_fornecedor:
            return re.sub(r"\D", "", match.group(1)) or "SEM_CNPJ"

    if primeiro_match is not None:
        return re.sub(r"\D", "", primeiro_match.group(1)) or "SEM_CNPJ"

    return "SEM_CNPJ"


RE_EMAIL_RAZAO_SOCIAL = re.compile(r"Empresa:\s*(.+?)\s+Endere[cç]o:", re.IGNORECASE)


def extrair_razao_social_email(texto_email: str) -> str:
    """Extrai a razão social do CLIENTE do texto achatado do e-mail —
    bloco "DADOS DA EMPRESA", campo "Empresa:" (confirmado nos .msg reais
    usados como fixture: "Empresa:   DISTRIBUICAO DE ALIMENTOS VANGUARDA
    S/A - V22-HOMERO Endereço: ..."). Mesmo bloco de onde `extrair_cnpj`
    já tira o CNPJ do cliente (vem antes do marcador "Fornecedor:").

    Retorna string vazia quando não encontrar — nenhuma etapa downstream
    depende de razão social pra funcionar, é só um dado extra pra
    relatório, então nunca deve travar o processamento do pedido.
    """
    match = RE_EMAIL_RAZAO_SOCIAL.search(texto_email)
    return match.group(1).strip() if match else ""


# A linha de cabeçalho do PDF traz "R. Social" duas vezes: primeiro o do
# Fornecedor (esta empresa, constante em todo o PDF), depois o do cliente
# ("Dados para Faturamento") — mesma convenção de ordem de
# `RE_PDF_LINHA_CNPJS`, ver ali.
RE_PDF_LINHA_RAZAO_SOCIAL = re.compile(
    r"R\.\s*Social\s+(.+?)\s+R\.\s*Social\s+(.+?)(?:\n|\s+Endere[cç]o)"
)


def extrair_razao_social_pdf(texto_pedido: str) -> str:
    """Extrai a razão social do CLIENTE do texto de um pedido do PDF
    "PEDIDO DE COMPRAS" (ver `extrair_itens_de_pdf`) — segunda ocorrência
    de "R. Social" na linha de cabeçalho, igual à lógica de
    `RE_PDF_LINHA_CNPJS` pro CNPJ. Retorna string vazia quando não achar.
    """
    match = RE_PDF_LINHA_RAZAO_SOCIAL.search(texto_pedido)
    return match.group(2).strip() if match else ""


RE_EMAIL_DATA_EMISSAO = re.compile(r"Emiss[aã]o:?\s*(\d{2}/\d{2}/\d{4})", re.IGNORECASE)


def extrair_data_emissao_email(texto_email: str) -> str:
    """Extrai a data de emissão do pedido do texto achatado do e-mail —
    bloco "DADOS DO PEDIDO", campo "Emissão:" (confirmado nos .msg reais
    usados como fixture: "Número do Pedido: 8595308 Emissão: 21/07/2026
    Comprador: ..."). Formato sempre DD/MM/AAAA nesse template.

    Retorna string vazia quando não encontrar — mesmo tratamento
    defensivo das outras extrações extras (razão social): é só um dado a
    mais pra relatório/pré-visualização, nunca deve travar o
    processamento do pedido.
    """
    match = RE_EMAIL_DATA_EMISSAO.search(texto_email)
    return match.group(1) if match else ""


# No PDF o rótulo é diferente do e-mail ("Data da emissão", sem dois
# pontos) e fica bem mais abaixo no layout, perto de "DADOS ADICIONAIS" —
# confirmado contra o fixture real e contra Pedido/JR MONANGE.pdf (match
# em exatamente 1 página de cada grupo de pedido, a que tem esse rodapé).
RE_PDF_DATA_EMISSAO = re.compile(r"Data da emiss[aã]o\s+(\d{2}/\d{2}/\d{4})", re.IGNORECASE)


def extrair_data_emissao_pdf(texto_pedido: str) -> str:
    """Extrai a data de emissão do texto de um pedido do PDF "PEDIDO DE
    COMPRAS" (ver `extrair_itens_de_pdf`) — campo "Data da emissão".
    Retorna string vazia quando não achar.
    """
    match = RE_PDF_DATA_EMISSAO.search(texto_pedido)
    return match.group(1) if match else ""


def parse_numero(valor: str, campo: str = "Quantidade") -> float:
    """Converte um número em formato brasileiro (vírgula decimal) para float."""
    if valor is None:
        raise ValueError(f"{campo} ausente no pedido.")

    texto = valor.strip()
    if not texto:
        raise ValueError(f"{campo} vazia no pedido.")

    texto_normalizado = texto.replace(".", "").replace(",", ".")

    try:
        return float(texto_normalizado)
    except ValueError:
        raise ValueError(f"{campo} inválida no pedido: '{texto}'.") from None


def formatar_quantidade(valor: float):
    """Retorna int quando o valor é inteiro, senão mantém o float."""
    if valor == int(valor):
        return int(valor)
    return valor


def normalizar_referencia(referencia: str) -> str:
    """Corrige um erro de digitação/OCR já observado em pedidos reais na
    referência (`Ref:`) do produto, cujo padrão é sempre "ME" seguido de
    dígitos (nunca outra letra):

    - a letra "O" no lugar do dígito "0" (ex.: "MEO761829" -> "ME0761829")
      — como "ME" é o único trecho alfabético válido do código, qualquer
      "O" fora dele só pode ser um "0" mal transcrito.

    Uma referência que chega sem o prefixo "ME" (ex.: "112939" ou, após a
    remoção do prefixo de filial, "23432") NÃO tem o prefixo adicionado
    automaticamente: não há garantia de que o código pretendido seja
    realmente esse, então é devolvida sem alteração e o item fica "não
    encontrado" na validação — pintado em vermelho na planilha — em vez de
    arriscar um código incorreto. A normalização só age quando tem certeza
    do problema.
    """
    if not referencia:
        return referencia

    texto = referencia.strip().upper()

    if texto.startswith("ME"):
        return "ME" + texto[2:].replace("O", "0")

    return texto


def extrair_itens_do_email(conteudo_arquivo: bytes, nome_arquivo: str):
    html = obter_html_da_mensagem(conteudo_arquivo, nome_arquivo)

    if html is None:
        raise ValueError("Não foi encontrado HTML no arquivo enviado.")

    soup = BeautifulSoup(html, "lxml")
    texto_email = soup.get_text(" ", strip=True)

    numero_pedido = extrair_numero_pedido(texto_email)
    cnpj_cliente = extrair_cnpj(texto_email)
    razao_social = extrair_razao_social_email(texto_email)
    data_emissao = extrair_data_emissao_email(texto_email)

    tabelas = soup.find_all("table")
    tabela_produtos = None

    for tabela in tabelas:
        texto = tabela.get_text(" ", strip=True).upper()
        if "ITENS DO PEDIDO" in texto:
            tabela_produtos = tabela.find_next("table")
            break

    if tabela_produtos is None:
        raise ValueError("Tabela dos produtos não encontrada.")

    linhas = tabela_produtos.find_all("tr")
    itens = []
    i = 0

    while i < len(linhas):
        tds = linhas[i].find_all("td")

        if len(tds) < 13:
            i += 1
            continue

        codigo = tds[1].get_text(strip=True)
        if i == 0 and codigo.lower() in {"item", "produto"}:
            i += 1
            continue

        try:
            un = tds[3].get_text(strip=True)
            emb_texto = tds[4].get_text(strip=True)
            qtde_texto = tds[5].get_text(strip=True)
            preco_un_texto = tds[6].get_text(strip=True)

            emb = parse_numero(emb_texto, campo="Emb")
            qtde = parse_numero(qtde_texto, campo="Qtde")
            quantidade = formatar_quantidade(emb * qtde)
            preco_pedido = parse_numero(preco_un_texto, campo="Preço Un.")

            referencia = ""
            if i + 1 < len(linhas):
                texto_linha = linhas[i + 1].get_text(" ", strip=True)
                ref_match = re.search(r"Ref:\s*(\S+)", texto_linha, re.IGNORECASE)
                if ref_match:
                    referencia = re.sub(r"^\d{4}-", "", ref_match.group(1))
                    referencia = normalizar_referencia(referencia)

            ean = ""
            if i + 2 < len(linhas):
                texto_linha = linhas[i + 2].get_text(" ", strip=True)
                ean_match = re.search(r"EAN:\s*(\d+)", texto_linha, re.IGNORECASE)
                if ean_match:
                    ean = ean_match.group(1)

            produto = f"0502-{referencia}" if referencia else ""

            itens.append({
                "cnpj": cnpj_cliente,
                "vendedor": "8888",
                "filial": "050201",
                "tipo": "Pedido Padrão",
                "condicao_pagamento": "RPPI - 55 DIAS",
                "produto": produto,
                "emb": "UN",
                "quantidade": quantidade,
                "referencia": referencia,
                "codigo_acrus": codigo,
                "ean": ean,
                "preco_pedido": preco_pedido,
            })

        except Exception as e:
            raise ValueError(f"Erro ao processar uma linha do e-mail: {e}") from e

        i += 2

    return numero_pedido, cnpj_cliente, razao_social, data_emissao, itens


# ------------------------------------------------------------
# Extração de .pdf — relatório "PEDIDO DE COMPRAS" (Consinco -
# RelPedSuprim). Diferente do .eml/.msg (sempre 1 pedido por arquivo), um
# único PDF pode conter VÁRIOS pedidos — um por filial do cliente, cada um
# ocupando 1-2 páginas (a 2ª página, quando existe, é só a continuação da
# lista de títulos financeiros em aberto, sem itens).
#
# Esse relatório não tem linhas de grade (extract_table() do pdfplumber
# não acha nada) — a extração é toda via texto + regex. Validado contra um
# pedido real de 17 páginas / 8 pedidos / 121 itens (ver tests/fixtures).
# ------------------------------------------------------------
RE_PDF_NUMERO_PEDIDO = re.compile(r"PEDIDO DE COMPRAS\s+(\d+)")

# A linha de cabeçalho sempre traz os dois CNPJs juntos, nessa ordem fixa:
# primeiro o do Fornecedor (esta empresa, constante em todo o PDF), depois
# o do cliente (bloco "Dados para Faturamento") — é o segundo que importa.
RE_PDF_LINHA_CNPJS = re.compile(
    r"CNPJ\s+(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}).*?CNPJ\s+(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})"
)

# Delimita a seção de itens: do fim do cabeçalho da tabela até "TOTAIS".
RE_PDF_SECAO_ITENS = re.compile(
    r"\(Unt\.\)\s*\(Tot\.\)\s*\(Unt\.\)\s*\(Tot\.\)(.*?)TOTAIS", re.DOTALL
)

# Referência (quase sempre "ME" + dígitos) e o bloco numérico "CX <emb>
# <qtde> <valor unit.> <valor item>" são casados por ORDEM, não por posição
# fixa um em relação ao outro — quando a descrição do produto é longa, ela
# quebra em duas linhas e o texto da referência pode cair antes ou depois
# do bloco numérico dependendo de onde a quebra acontece.
RE_PDF_REF = re.compile(r"\bME\d{5,9}\b")
# Caso real (pedido de 39 páginas, marca Loréal): alguns itens não têm
# referência no formato "ME" + dígitos — vêm com um código só numérico
# (ex.: "REF: 30162", ou só "32229" sozinho na linha, sem o rótulo) ou até
# sem referência nenhuma na seção. Usar só RE_PDF_REF.findall() faria esses
# itens sumirem da lista de referências e desalinhar por ORDEM a referência
# de todos os itens seguintes — ver `_referencias_por_item_pdf`, que casa
# cada bloco numérico com sua própria janela de texto em vez de duas listas
# soltas, então um item sem "ME" vira só uma referência vazia/numérica
# nesse item específico (sem afetar os outros). Ancorado em linha inteira
# (`^...$` com re.MULTILINE) pra não casar o final de um valor monetário
# (ex.: o "00" de "0,00") por acidente.
RE_PDF_REF_BRUTA = re.compile(
    r"^\s*REF:\s*(\d{4,9})\s*$|^\s*(\d{4,9})\s*$", re.MULTILINE
)
# A coluna "Emb" quase sempre traz "CX", mas um produto pode vir vendido em
# outro tipo de embalagem (ex.: "UN", quando o item é vendido por unidade,
# não por caixa — caso real já visto num pedido de 54 páginas; "FR" de
# frasco, caso real visto num pedido de perfumaria/cosméticos — ex.: "LEITE
# COLONIA 100 ML"; "DP" de display, caso real visto no mesmo pedido de 39
# páginas citado acima). Reconhecer só "CX" faria o bloco numérico desse
# item não casar, desalinhando a contagem referência/bloco a partir dali (e
# corrompendo o pareamento por ORDEM de todos os itens seguintes, mesmo
# quando a contagem total acaba empatando por coincidência). Mesmo
# vocabulário de tipos já usado no cadastro de embalagens (ver
# produtos_db/_nivel_prioridade_embalagem) — mas, diferente de lá, aqui a
# lista precisa ser explícita (não dá pra aceitar "qualquer palavra de 2
# letras" sem risco de casar lixo do cabeçalho de página de continuação,
# que se intercala no meio da seção de itens).
#
# Depois do Emb, o cabeçalho tem "Quantidade / Qtd.Canc. / Valor Unitário
# / Valor Item / Custo Bruto / Valor IPI / Valor ICMS ST / Valor Desp.",
# mas "Qtd.Canc." só aparece no TEXTO quando o PDF a imprime preenchida
# (caso real: pedido da Loréal não imprime, pedido da Coty imprime
# "0,00") — por isso captura o Emb e TODO o resto de números daquela
# linha (sempre a mesma linha física, nunca atravessa quebra), e
# `_desmembrar_bloco_numerico` decide depois, por aritmética, quais
# desses números são Quantidade/Valor Unitário/Valor Item — não dá pra
# confiar numa posição fixa pros números depois do Emb.
RE_PDF_BLOCO_NUMERICO = re.compile(
    r"\b(?:CX|UN|CT|DZ|FD|FR|DP)[ \t]+(\d+)((?:[ \t]+[\d.,]+)+)"
)


def _desmembrar_bloco_numerico(bloco: re.Match) -> tuple[str, str, str, str]:
    """Separa um bloco numérico (ver RE_PDF_BLOCO_NUMERICO) nos 4 campos
    que o resto do código usa: Emb, Quantidade, Valor Unitário e Valor
    Item (texto, ainda não convertido pra float).

    Caso real que motivou essa função (pedido da marca Coty, PDF
    diferente do da Loréal usado nos outros comentários desta seção):
    a coluna "Qtd.Canc." vem preenchida com "0,00" em vez de em branco,
    deslocando por posição fixa tudo que vem depois — "Valor Unitário"
    passava a ser lido como se fosse essa coluna extra (sempre "0,00"),
    zerando `preco_pedido` do item inteiro. Em vez de assumir posição
    fixa, acha o par de números onde
    `valor_unitário × quantidade ≈ valor_item` — a única relação
    aritmética garantida entre duas colunas consecutivas (ver docstring
    de `extrair_itens_de_pdf`) — e usa esse par como Valor
    Unitário/Valor Item, não importa quantas colunas extras existam no
    meio.
    """
    emb_texto = bloco.group(1)
    numeros = bloco.group(2).split()
    qtde_texto = numeros[0]
    qtde = parse_numero(qtde_texto, campo="Quantidade")

    for indice in range(1, len(numeros) - 1):
        candidato_unitario = parse_numero(numeros[indice], campo="Valor Unitário")
        candidato_item = parse_numero(numeros[indice + 1], campo="Valor Item")
        if math.isclose(candidato_unitario * qtde, candidato_item, abs_tol=0.01):
            return emb_texto, qtde_texto, numeros[indice], numeros[indice + 1]

    # Nenhum par bateu (nunca visto na prática) — assume a posição sem
    # coluna "Qtd.Canc." extra, igual ao comportamento de antes dessa
    # função existir.
    return emb_texto, qtde_texto, numeros[1], numeros[2]


def _referencias_por_item_pdf(secao_itens: str, blocos: list[re.Match]) -> list[str]:
    """Casa uma referência (pode vir vazia) pra cada bloco numérico de
    `blocos` (ver RE_PDF_BLOCO_NUMERICO), na ORDEM em que aparecem — sempre
    devolve `len(blocos)` referências, nunca menos, mesmo quando um item
    não tem nenhuma referência reconhecível (ver RE_PDF_REF_BRUTA acima).

    A "janela" de um item é o texto entre o fim do seu próprio bloco
    numérico e o início do bloco numérico do item seguinte (ou o fim da
    seção, pro último item) — isola exatamente o trecho de descrição/REF
    que sobrou depois do bloco, sem risco de pegar a referência do item
    errado por ordem (cada janela só pode conter a referência do seu
    próprio item, nunca a de outro).

    Caso real (último item de um pedido, sem nenhuma linha de continuação
    depois do bloco — ver pedido 9180581 do PDF de 39 páginas, item "TINT
    NUTRISSE 45G AVEIA"): a referência cabe inteira ANTES do bloco, na
    MESMA linha da descrição (ex.: "...- REF: ME0766700 CX 6 1,00..."),
    sem nada depois do bloco pra essa janela encontrar. Quando a janela
    depois do bloco não acha nada, cai pro trecho ANTES do bloco (mesma
    linha) antes de desistir e devolver referência vazia.
    """
    referencias = []
    for indice, bloco in enumerate(blocos):
        inicio_janela = bloco.end()
        fim_janela = blocos[indice + 1].start() if indice + 1 < len(blocos) else len(secao_itens)
        janela = secao_itens[inicio_janela:fim_janela]

        match_ref = RE_PDF_REF.search(janela)
        if match_ref:
            referencias.append(match_ref.group(0))
            continue

        match_bruta = RE_PDF_REF_BRUTA.search(janela)
        if match_bruta:
            referencias.append(match_bruta.group(1) or match_bruta.group(2))
            continue

        inicio_linha = secao_itens.rfind("\n", 0, bloco.start()) + 1
        trecho_antes_do_bloco = secao_itens[inicio_linha:bloco.start()]
        match_antes = RE_PDF_REF.search(trecho_antes_do_bloco)
        referencias.append(match_antes.group(0) if match_antes else "")

    return referencias


# Código do cliente pra esse produto (coluna "Seq" / "Seq Produtos a
# Receber" do PDF — o mesmo conceito do "Cod. Acrus"/"Produto" já extraído
# do e-mail, usado hoje só como informação na planilha de Crítica; ver
# `salvar_de_para_cliente`/`buscar_de_para_cliente` em produtos_db.py pra
# onde esse valor passa a ser usado de verdade). Sempre cola direto no
# início da descrição do item, na MESMA linha onde o bloco numérico
# começa (ex.: "150837COND ELSEVE 200ML..." -> código "150837") — nunca
# na linha anterior/seguinte, diferente da referência (ver
# `_referencias_por_item_pdf`).
def _codigos_cliente_por_item_pdf(secao_itens: str, blocos: list[re.Match]) -> list[str]:
    """Casa um código de cliente (pode vir vazio) pra cada bloco numérico
    de `blocos`, na ORDEM em que aparecem — mesma garantia de
    `_referencias_por_item_pdf` (sempre devolve `len(blocos)` códigos)."""
    codigos = []
    for bloco in blocos:
        inicio_linha = secao_itens.rfind("\n", 0, bloco.start()) + 1
        trecho_antes_do_bloco = secao_itens[inicio_linha:bloco.start()]
        match = re.match(r"\s*(\d{4,9})", trecho_antes_do_bloco)
        codigos.append(match.group(1) if match else "")

    return codigos


def extrair_itens_de_pdf(conteudo: bytes, nome_arquivo: str) -> list[tuple[str, str, str, str, list[dict]]]:
    """Extrai um ou mais pedidos de um PDF "PEDIDO DE COMPRAS". Devolve uma
    lista de (numero_pedido, cnpj_cliente, razao_social, data_emissao,
    itens) — um elemento por pedido encontrado no arquivo (pode ser só
    um).

    Convenções confirmadas com o usuário (não são dedução — são regra de
    negócio explícita):
    - número do pedido: canto superior direito ("PEDIDO DE COMPRAS NNNNN/L"),
      sem o sufixo de letra;
    - CNPJ do cliente: bloco "Dados para Faturamento" — o CNPJ do
      Fornecedor aparece antes, na mesma linha, e NÃO é o cliente;
    - código do produto: o texto depois de "REF:" na descrição do item;
    - quantidade exportada: Emb (unidades por caixa, na frente do tipo de
      embalagem) × Quantidade do PDF (número de caixas pedidas) — ex.:
      "CX 6 2,00" = 2 caixas de 6 unidades = 12 unidades. Correção: até a
      v1.8.3 a coluna "Quantidade" do PDF era ignorada (quantidade =
      só "Emb"), o que dava a quantidade errada sempre que "Quantidade"
      não era 1 — confirmado com dados reais (`quantidade × preco_pedido`
      só bate com "Valor Item" usando as duas colunas multiplicadas);
    - preço unitário exportado: "Valor Unitário" do PDF é o preço da CAIXA
      inteira (confirmado: Valor Unitário × coluna "Quantidade" = "Valor
      Item"), não da unidade individual — por isso é dividido pelo
      número da coluna "Emb" (não pela quantidade total) antes de virar
      `preco_pedido`, pra ficar na mesma unidade (preço por unidade
      individual) que o cadastro usa na regra de divergência de preço
      (ver `avaliar_falta`).
    """
    with pdfplumber.open(BytesIO(conteudo)) as pdf:
        textos_por_pagina = [pagina.extract_text() or "" for pagina in pdf.pages]

    if not textos_por_pagina:
        raise ValueError("Não foi possível ler nenhuma página do PDF.")

    # Agrupa páginas por número de pedido — só inicia um grupo novo quando
    # o número muda (a página de continuação repete o mesmo cabeçalho).
    grupos = []
    numero_atual = None
    paginas_atual = []
    for texto in textos_por_pagina:
        match_numero = RE_PDF_NUMERO_PEDIDO.search(texto)
        numero_desta_pagina = match_numero.group(1) if match_numero else numero_atual

        if numero_desta_pagina != numero_atual and numero_atual is not None:
            grupos.append((numero_atual, "\n".join(paginas_atual)))
            paginas_atual = []

        numero_atual = numero_desta_pagina
        paginas_atual.append(texto)

    if numero_atual is not None:
        grupos.append((numero_atual, "\n".join(paginas_atual)))

    if not grupos:
        raise ValueError('Não foi encontrado nenhum "PEDIDO DE COMPRAS" no PDF.')

    pedidos = []
    for numero_pedido, texto_pedido in grupos:
        match_cnpjs = RE_PDF_LINHA_CNPJS.search(texto_pedido)
        if not match_cnpjs:
            raise ValueError(
                f"Pedido {numero_pedido}: CNPJ do cliente não encontrado (Dados para Faturamento)."
            )
        cnpj_cliente = re.sub(r"\D", "", match_cnpjs.group(2))
        razao_social = extrair_razao_social_pdf(texto_pedido)
        data_emissao = extrair_data_emissao_pdf(texto_pedido)

        match_secao = RE_PDF_SECAO_ITENS.search(texto_pedido)
        secao_itens = match_secao.group(1) if match_secao else ""

        matches_bloco = list(RE_PDF_BLOCO_NUMERICO.finditer(secao_itens))
        blocos = [_desmembrar_bloco_numerico(m) for m in matches_bloco]
        refs = _referencias_por_item_pdf(secao_itens, matches_bloco)
        codigos_cliente = _codigos_cliente_por_item_pdf(secao_itens, matches_bloco)

        itens = []
        for referencia_bruta, codigo_cliente, (emb_texto, qtde_texto, valor_unit_texto, _valor_item_texto) in zip(
            refs, codigos_cliente, blocos
        ):
            referencia = normalizar_referencia(referencia_bruta)
            emb = parse_numero(emb_texto, campo="Emb")
            qtde = parse_numero(qtde_texto, campo="Quantidade")
            valor_unitario_caixa = parse_numero(valor_unit_texto, campo="Valor Unitário")

            # Quantidade total em unidades individuais = Emb (unidades por
            # caixa) x Qtde (caixas pedidas) — ex.: "CX 6 2,00" = 2 caixas
            # de 6 unidades = 12 unidades. Confere com Valor Item (Valor
            # Unitário x Qtde = Valor Item, já confirmado): quantidade x
            # preco_pedido == Valor Item só bate assim; usar só "Emb"
            # (ignorando Qtde) dá a quantidade errada sempre que a coluna
            # "Quantidade" do PDF não é 1 — bug real já visto em pedidos
            # reais (ex.: Emb=6/Qtde=2/Valor Unitário=49,50 -> deveria ser
            # 12 unidades, não 6).
            quantidade = formatar_quantidade(emb * qtde)
            preco_pedido = valor_unitario_caixa / emb if emb else valor_unitario_caixa

            itens.append({
                "cnpj": cnpj_cliente,
                "vendedor": "8888",
                "filial": "050201",
                "tipo": "Pedido Padrão",
                "condicao_pagamento": "RPPI - 55 DIAS",
                "produto": f"0502-{referencia}" if referencia else "",
                "emb": "UN",
                "quantidade": quantidade,
                "referencia": referencia,
                "codigo_acrus": codigo_cliente,
                "ean": "",
                "preco_pedido": preco_pedido,
            })

        if not itens:
            raise ValueError(f"Pedido {numero_pedido}: nenhum item encontrado na tabela.")

        pedidos.append((numero_pedido, cnpj_cliente, razao_social, data_emissao, itens))

    return pedidos


def _calcular_valor_total_itens(itens: list[dict]) -> float:
    """Soma quantidade x preço do pedido de cada item — mesma definição
    de "valor total" usada no resto do app (relatórios, histórico). Dá o
    mesmo resultado do campo "Valor total do pedido" que o próprio PDF
    informa (confirmado contra o fixture real: 2.373,96 nos dois), sem
    precisar extrair mais um texto frágil — e funciona igual pro e-mail,
    que não tem esse campo escrito em lugar nenhum.
    """
    total = 0.0
    for item in itens:
        quantidade = item.get("quantidade")
        preco = item.get("preco_pedido")
        if quantidade is not None and preco is not None:
            total += quantidade * preco
    return total


def parsear_arquivo_pedido(nome: str, conteudo: bytes) -> dict:
    """Extrai o(s) pedido(s) de um arquivo — .eml/.msg (sempre 1 pedido) ou
    .pdf (pode ser vários, ver `extrair_itens_de_pdf`). Pensada para ser
    chamada via `ProcessPoolExecutor` (ver web_app.py/app.py), porque é a
    etapa que concentra quase todo o tempo de processamento de um `.msg`
    real: a extração do HTML de um `.msg` sem corpo HTML nativo precisa
    de-encapsular o corpo RTF (biblioteca `extract_msg` + `RTFDE`), que faz
    um parse gramatical completo e pode levar vários segundos por
    arquivo — e é só isso (CPU, puro Python, preso ao GIL) que vale a pena
    rodar em processos separados em vez de um laço serial.

    Precisa ser uma função de topo de módulo (não um closure/lambda) para
    ser "picklable" e funcionar com `ProcessPoolExecutor` no Windows.
    Nunca propaga exceção — devolve o erro no dict, porque uma falha num
    arquivo do lote não deve derrubar os outros.

    Devolve sempre uma lista em `"pedidos"` (1 item pra .eml/.msg, 1+ pra
    .pdf) — quem chama não precisa distinguir a origem do arquivo.
    """
    try:
        nome_lower = nome.lower()
        if nome_lower.endswith(".pdf"):
            pedidos_encontrados = extrair_itens_de_pdf(conteudo, nome)
        else:
            numero_pedido, cnpj_cliente, razao_social, data_emissao, itens = extrair_itens_do_email(conteudo, nome_lower)
            pedidos_encontrados = [(numero_pedido, cnpj_cliente, razao_social, data_emissao, itens)]

        return {
            "nome": nome,
            "ok": True,
            "pedidos": [
                {
                    "numero_pedido": numero_pedido,
                    "cnpj_cliente": cnpj_cliente,
                    "razao_social": razao_social,
                    "data_emissao": data_emissao,
                    "valor_total_pedido": _calcular_valor_total_itens(itens),
                    "itens": itens,
                }
                for numero_pedido, cnpj_cliente, razao_social, data_emissao, itens in pedidos_encontrados
            ],
        }
    except Exception as e:
        return {"nome": nome, "ok": False, "erro": str(e)}


def _ajustar_largura_colunas_pelo_cabecalho(ws, cabecalho: list[str]) -> None:
    """Expande a largura de cada coluna pro tamanho do texto do cabeçalho
    (mais uma margem pequena) — sem isso, o Excel abre a planilha com a
    largura padrão genérica, cortando visualmente até o próprio título da
    coluna (ex.: "Condição de Pagamento", "Valor Total de Tabela"). Não
    considera o conteúdo das linhas de dados, só o cabeçalho mesmo.
    """
    for indice, titulo in enumerate(cabecalho, start=1):
        ws.column_dimensions[get_column_letter(indice)].width = len(titulo) + 2


def trim_empty_trailing_rows(ws):
    last_non_empty = 0
    for row in range(1, ws.max_row + 1):
        if any(ws.cell(row=row, column=col).value not in (None, "") for col in range(1, ws.max_column + 1)):
            last_non_empty = row

    if last_non_empty and last_non_empty < ws.max_row:
        ws.delete_rows(last_non_empty + 1, ws.max_row - last_non_empty)


def linha_da_planilha(item: dict, numero_pedido: str = None) -> list:
    # O número do pedido vem do próprio item quando presente — é o que
    # permite misturar itens de pedidos diferentes numa única planilha
    # (ver "juntar pedidos num arquivo só" em criar_planilha_pedido). O
    # parâmetro `numero_pedido` continua existindo só como retrocompat
    # para quando todo mundo na lista é do mesmo pedido.
    numero = item.get("numero_pedido") or numero_pedido
    return [
        item["cnpj"],
        item["vendedor"],
        item["filial"],
        item["tipo"],
        item["condicao_pagamento"],
        item["produto"],
        item["emb"],
        item["quantidade"],
        f"NF rerente ao pedido {numero}",
    ]


def criar_planilha_pedido(
    itens, numero_pedido: str = None, validacoes=None, mantidos_por_divergencia=None,
    ajustados_por_estoque=None,
) -> BytesIO:
    """Gera a planilha do pedido.

    `numero_pedido` é usado como o número de TODAS as linhas quando os
    itens não trazem seu próprio `numero_pedido` — é o caso normal (1
    pedido por planilha). Para juntar itens de vários pedidos numa única
    planilha, marque `item["numero_pedido"]` em cada item antes de chamar
    esta função (cada linha usa o número do seu próprio item nesse caso) e
    não precisa passar `numero_pedido` aqui.

    `validacoes`, se informado, deve ter o mesmo tamanho de `itens`, com dicts
    {"encontrado": bool, "ativo": bool|None, "estoque": float|None} por item
    (ver produtos_db.resolver_itens). Item não encontrado no cadastro ou
    inativo tem a fonte da linha pintada de vermelho. Itens com estoque
    insuficiente já não devem estar em `itens` — são retirados antes, via
    `avaliar_falta`, e vão para a planilha de faltas (exceto os ajustados —
    ver `ajustados_por_estoque` abaixo).

    `mantidos_por_divergencia`, se informado, deve ter o mesmo tamanho de
    `itens` — True marca um item que teria sido cortado só por divergência
    de preço, mas o usuário optou por manter no pedido (ver avaliar_falta).
    Esses itens têm a célula da linha pintada de amarelo, em vez do
    vermelho de validação.

    `ajustados_por_estoque`, se informado, deve ter o mesmo tamanho de
    `itens` — True marca um item exportado com quantidade reduzida por
    estoque parcial (ver `quantidade_ajustada` em `avaliar_falta`; o item
    já chega aqui com `item["quantidade"]` já ajustada). Pintado de
    laranja, cor diferente da divergência de preço mantida.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Pedidos"
    ws.append(CABECALHO)
    _ajustar_largura_colunas_pelo_cabecalho(ws, CABECALHO)

    for indice, item in enumerate(itens):
        ws.append(linha_da_planilha(item, numero_pedido))
        linha_planilha = ws.max_row

        if mantidos_por_divergencia and mantidos_por_divergencia[indice]:
            for coluna in range(1, len(CABECALHO) + 1):
                ws.cell(row=linha_planilha, column=coluna).fill = PREENCHIMENTO_DIVERGENCIA_MANTIDA
            continue

        if ajustados_por_estoque and ajustados_por_estoque[indice]:
            for coluna in range(1, len(CABECALHO) + 1):
                ws.cell(row=linha_planilha, column=coluna).fill = PREENCHIMENTO_AJUSTE_ESTOQUE
            continue

        validacao = validacoes[indice] if validacoes else None

        if validacao is None:
            continue

        if not validacao.get("encontrado") or validacao.get("ativo") is False:
            for coluna in range(1, len(CABECALHO) + 1):
                ws.cell(row=linha_planilha, column=coluna).font = FONTE_ALERTA

    trim_empty_trailing_rows(ws)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def _nivel_prioridade_embalagem(tipo_embalagem: str) -> int:
    """Hierarquia de preferência entre tipos de embalagem (decisão de
    negócio, confirmada com o usuário após um caso real de produção):
    "CX" é sempre a ÚLTIMA opção entre as não-UN (nível 2); qualquer outro
    tipo — "DZ", "CT", "FD", ou um tipo não previsto que venha a aparecer
    no cadastro — fica no nível 1 (preferido sobre "CX"). "UN" não entra
    aqui: é tratada separadamente, sempre em primeiro lugar, antes desta
    função ser chamada (ver `escolher_embalagem_exportacao`).

    Isso existe porque o fator de conversão sozinho NÃO é um bom critério
    de preferência: já tivemos um caso real (produto 0502-ME0766895) em
    que, entre "CX"=6 e "DZ"=12 (as duas dividindo a quantidade pedida
    exato), o correto era escolher "DZ" (fator maior) — exportar em "CX"
    nesse caso está errado mesmo fechando a conta certo.
    """
    return 2 if tipo_embalagem == "CX" else 1


def _embalagens_validas(embalagens: list[dict]) -> list[dict]:
    """Embalagens com fator de conversão realmente utilizável em contas
    (maior que zero) — usadas depois de já decidido que o produto não tem
    `UN` (ver `escolher_embalagem_exportacao`/`preco_unitario_normalizado`,
    que checam isso antes de chamar esta função).

    Usa `is not None`/`> 0` em vez de um teste de verdade simples
    (`if e.get("fator_conversao")`), que excluiria por engano um fator
    gravado como `0` só por ele ser "falsy" em Python — e um fator `0`
    (ou negativo) nunca pode entrar nas contas de divisão abaixo, senão
    levanta `ZeroDivisionError` ou devolve um resultado sem sentido.
    """
    return [
        e for e in embalagens
        if e.get("fator_conversao") is not None and e["fator_conversao"] > 0
    ]


def escolher_embalagem_exportacao(
    quantidade_un: float | None, estoque: float | None, embalagens: list[dict]
) -> tuple[str | None, float | None, str | None]:
    """Decide a Emb/Quantidade a gravar na planilha de Pedido pra um item,
    a partir das embalagens cadastradas pro produto (ver
    `produtos_db.resolver_itens_com_detalhes`, campo "embalagens").

    Regras (decisão de negócio, confirmada com o usuário):
    - produto tem "UN" cadastrada, ou não tem NENHUMA embalagem cadastrada
      (sincronização nunca trouxe, ou cadastro manual sem esse dado) ->
      exporta em UN, quantidade original, sem conversão nenhuma — essa é a
      rede de segurança que preserva o comportamento de sempre;
    - produto não tem UN, mas tem outras embalagens (CX, CT, DZ...): entre
      as que dividem a quantidade pedida exato, usa a de MAIOR prioridade
      na hierarquia (`_nivel_prioridade_embalagem` — "CX" sempre por
      último), desempatando por MENOR fator de conversão entre as do mesmo
      nível (ex.: entre "DZ"=12 e "CX"=6, ambas dividindo exato, usa "DZ",
      mesmo tendo fator maior — "CX" só é escolhida se for a única opção);
    - nenhuma divide exato: só pode ser usada pra arredondar uma embalagem
      que caiba pelo menos um pacote dela (fator <= quantidade pedida);
      entre as que cabem, a mesma hierarquia decide qual usar. Se NENHUMA
      embalagem couber nem um pacote (quantidade pedida menor que a menor
      delas) -> devolve uma crítica em vez de (emb, quantidade) — vira
      falta, não vai pro Pedido (ver `avaliar_falta`);
    - escolhida a embalagem pra arredondar, arredonda a quantidade pra
      CIMA se o estoque cobrir esse arredondamento (não manda menos que o
      pedido), senão arredonda pra BAIXO (não promete estoque que não
      existe).

    Retorna (emb, quantidade, critica). Quando `critica` não é None, `emb`
    e `quantidade` são None — o item deve ser tratado como falta. Quando
    `critica` é None, `emb`/`quantidade` são os valores a gravar na
    planilha (podem ser iguais aos do item original, quando nenhuma
    conversão se aplica).
    """
    if quantidade_un is None:
        return "UN", quantidade_un, None

    # tem_un é verificado na lista BRUTA (antes de filtrar por fator
    # válido) — uma linha "UN" com fator corrompido (ex.: 0, de uma
    # sincronização ruim) ainda conta como "produto vende em UN", porque
    # esse ramo nem usa o fator pra nada (devolve a quantidade original).
    # Checar isso só depois do filtro faria um fator==0 (falsy em Python)
    # esconder a linha UN e converter o pedido pra uma embalagem errada.
    tem_un = any(e.get("tipo_embalagem") == "UN" for e in embalagens)
    if tem_un or not embalagens:
        return "UN", quantidade_un, None

    candidatas = _embalagens_validas(embalagens)
    if not candidatas:
        return "UN", quantidade_un, None

    candidatas = sorted(
        candidatas,
        key=lambda e: (_nivel_prioridade_embalagem(e["tipo_embalagem"]), e["fator_conversao"]),
    )

    exatas = [e for e in candidatas if quantidade_un % e["fator_conversao"] == 0]
    if exatas:
        escolhida = exatas[0]
        return (
            escolhida["tipo_embalagem"],
            formatar_quantidade(quantidade_un / escolhida["fator_conversao"]),
            None,
        )

    viaveis = [e for e in candidatas if e["fator_conversao"] <= quantidade_un]
    if not viaveis:
        menor = min(candidatas, key=lambda e: e["fator_conversao"])
        return (
            None,
            None,
            f"Estoque insuficiente para fechar embalagem mínima "
            f"({menor['tipo_embalagem']}={formatar_quantidade(menor['fator_conversao'])})",
        )

    escolhida = viaveis[0]
    fator = escolhida["fator_conversao"]

    qtde_cima = math.ceil(quantidade_un / fator)
    un_equivalente_cima = qtde_cima * fator

    if estoque is not None and estoque >= un_equivalente_cima:
        quantidade_embalagem = qtde_cima
    else:
        quantidade_embalagem = math.floor(quantidade_un / fator)

    return escolhida["tipo_embalagem"], formatar_quantidade(quantidade_embalagem), None


def preco_unitario_normalizado(preco_unitario: float | None, embalagens: list[dict]) -> float | None:
    """Preço de tabela por UN, a partir do preço bruto do cadastro
    (`produtos.preco_unitario`, sincronizado do campo `UnitPrice` do
    Salesforce).

    Esse preço bruto só é garantidamente "por unidade individual" quando o
    produto tem `UN` cadastrada entre as embalagens. Quando NÃO tem (só
    vende empacotado), o `UnitPrice` do Salesforce se refere ao preço da
    EMBALAGEM de referência — a mesma que `escolher_embalagem_exportacao`
    prefere na hierarquia por tipo (`_nivel_prioridade_embalagem`: "CX"
    sempre por último), não a um valor já por unidade. Caso real que
    revelou isso: produto 0502-ME0768826, sem `UN`, com `DZ`=12 e `CX`=6 —
    `UnitPrice`=65,40 é o preço da `DZ` (dúzia) inteira; dividido por 12 dá
    o preço por unidade (5,45), que é o valor comparável com
    `item["preco_pedido"]` (sempre por unidade — ver `avaliar_falta`).

    Devolve o preço sem alteração quando não há embalagens cadastradas (ou
    `preco_unitario` é `None`) — mesma rede de segurança de
    `escolher_embalagem_exportacao`: sem dado de embalagem, assume-se que o
    preço já é por unidade, preservando o comportamento de sempre.
    """
    if preco_unitario is None:
        return None

    # Mesmo motivo de escolher_embalagem_exportacao: tem_un é verificado na
    # lista bruta, antes do filtro por fator válido.
    tem_un = any(e.get("tipo_embalagem") == "UN" for e in embalagens)
    if tem_un or not embalagens:
        return preco_unitario

    candidatas = _embalagens_validas(embalagens)
    if not candidatas:
        return preco_unitario

    referencia = min(
        candidatas,
        key=lambda e: (_nivel_prioridade_embalagem(e["tipo_embalagem"]), e["fator_conversao"]),
    )
    return preco_unitario / referencia["fator_conversao"]


def avaliar_falta(
    item: dict, validacao: dict, manter_divergencia_preco: bool = False
) -> tuple[bool, str | None, bool, float | None]:
    """Decide se um item é falta e monta a crítica correspondente.

    Só avalia itens encontrados no cadastro (sem cadastro não há como saber
    se está inativo, sem estoque ou com preço divergente — ver 5.3 da
    documentação técnica). Cinco condições, independentes entre si:
    - inativo (Ativo = falso no cadastro);
    - sem estoque (Qtd. em Estoque <= 0);
    - estoque insuficiente (quantidade pedida maior que o estoque disponível,
      com estoque disponível maior que zero — estoque zero já cai em "sem
      estoque" acima);
    - divergência de preço (preço do pedido menor que o preço de tabela,
      este normalizado por unidade via `preco_unitario_normalizado` — ver
      ali o porquê);
    - embalagem mínima não fechada: produto não vende em UN e a quantidade
      pedida é menor que a menor embalagem cadastrada — ver
      `escolher_embalagem_exportacao`;
    - quantidade pedida inválida (zero ou negativa) — nenhuma etapa do
      parsing valida isso antes daqui (uma célula malformada como "0,00",
      ou um artefato de digitação/OCR com sinal de menos, chegaria intacto
      até a planilha final sem essa checagem).

    Quando mais de uma se aplica ao mesmo item, todas as críticas entram
    na mesma célula, separadas por " / ".

    `manter_divergencia_preco` é a escolha do usuário (feita uma vez por
    lote, no modal de geração) de manter no pedido principal os itens cuja
    única crítica é divergência de preço — ver 5.5 da documentação técnica.
    Só tem efeito quando divergência de preço é a ÚNICA crítica aplicável:
    se o item também estiver inativo/sem estoque/com estoque insuficiente,
    ele continua sendo cortado normalmente, independente dessa escolha.

    Retorna (eh_falta, critica, mantido_por_divergencia, quantidade_ajustada):
    - `eh_falta`: True se o item tem pelo menos uma crítica (deve aparecer
      na planilha de faltas); `critica` é None quando `eh_falta` é False.
    - `mantido_por_divergencia`: True quando o item NÃO deve ser cortado da
      planilha principal apesar de `eh_falta` ser True — nesse caso quem
      chama (web_app.py/app.py) deve manter o item no Pedido, e tanto o
      Pedido quanto a Falta pintam a linha de amarelo em vez de cortar.
    - `quantidade_ajustada`: decisão de negócio — quando "Estoque
      insuficiente" é a ÚNICA crítica de estoque/validade/embalagem
      aplicável (nunca junto de inativo, quantidade inválida ou embalagem
      mínima não fechada), em vez de cortar o item inteiro ele é exportado
      no Pedido com `PROPORCAO_EXPORTACAO_ESTOQUE_PARCIAL` (100%) do estoque
      disponível, arredondado pra baixo. `None` quando essa condição não
      se aplica (inclusive quando o resultado arredondaria pra zero — não
      há nada físico pra exportar nesse caso, então o item continua sendo
      cortado como antes). Quem chama deve: manter o item no Pedido com
      `quantidade = quantidade_ajustada` (não cortar, mesmo com
      `eh_falta=True`), mas a linha de Crítica continua sendo gerada
      normalmente, com a quantidade ORIGINAL solicitada — é só um registro
      do ajuste, não afeta `eh_falta`.
    """
    if not validacao.get("encontrado"):
        return False, None, False, None

    criticas_estoque_status = []

    inativo = validacao.get("ativo") is False
    estoque = validacao.get("estoque")
    sem_estoque = estoque is not None and estoque <= 0

    if inativo and sem_estoque:
        criticas_estoque_status.append("Item inativo e sem estoque")
    elif inativo:
        criticas_estoque_status.append("Item inativo")
    elif sem_estoque:
        criticas_estoque_status.append("Sem estoque")

    quantidade = item.get("quantidade")
    quantidade_invalida = quantidade is not None and quantidade <= 0
    if quantidade_invalida:
        criticas_estoque_status.append(f"Quantidade inválida ({formatar_quantidade(quantidade)})")

    estoque_insuficiente = (
        estoque is not None and estoque > 0 and quantidade is not None and quantidade > estoque
    )
    if estoque_insuficiente:
        criticas_estoque_status.append("Estoque insuficiente")

    preco_pedido = item.get("preco_pedido")
    preco_tabela = preco_unitario_normalizado(validacao.get("preco_unitario"), validacao.get("embalagens") or [])
    # Comparação em centavos (2 casas), não no valor cru: preco_pedido
    # quase sempre vem de uma divisão (Valor Unitário do PDF / Emb — ver
    # extrair_itens_de_pdf) e preco_tabela também pode vir de uma divisão
    # (preco_unitario_normalizado, 5.5+) — ponto flutuante não representa
    # exatamente a maioria dos valores decimais (ex.: 49.80/12 vira
    # 4.1499999999999995, não 4.15), e uma comparação "<" no valor cru
    # marcaria dois preços IGUAIS em reais como divergência só por esse
    # ruído de representação binária, bem abaixo do que importa em
    # dinheiro de verdade.
    divergencia_preco = (
        preco_pedido is not None
        and preco_tabela is not None
        and round(preco_pedido, 2) < round(preco_tabela, 2)
    )

    criticas = list(criticas_estoque_status)
    if divergencia_preco:
        criticas.append("Divergência de preço - Preço de tabela, maior que o preço do cliente")

    _emb, _qtde, critica_embalagem = escolher_embalagem_exportacao(
        quantidade, estoque, validacao.get("embalagens") or []
    )
    if critica_embalagem:
        # Mesmo tratamento das críticas de estoque acima: bloqueia "manter
        # por divergência" — não dá pra fechar a embalagem mínima não é um
        # problema de preço, então essa escolha do usuário não se aplica.
        criticas_estoque_status.append(critica_embalagem)
        criticas.append(critica_embalagem)

    if not criticas:
        return False, None, False, None

    # Quantidade ajustada por estoque parcial: só quando "Estoque
    # insuficiente" é a ÚNICA crítica de estoque/validade/embalagem deste
    # item (lista abaixo tem exatamente um elemento, e é esse) — mesmo
    # critério de exclusividade usado por mantido_por_divergencia acima.
    # Combinado com divergência de preço tudo bem (são independentes): o
    # item é ajustado e a Crítica registra os dois motivos juntos.
    quantidade_ajustada = None
    if criticas_estoque_status == ["Estoque insuficiente"]:
        candidato = math.floor(estoque * PROPORCAO_EXPORTACAO_ESTOQUE_PARCIAL)
        if candidato > 0:
            quantidade_ajustada = candidato
            texto_ajuste = (
                f"Estoque insuficiente - exportado {formatar_quantidade(quantidade_ajustada)} de "
                f"{formatar_quantidade(quantidade)} solicitado(s) "
                f"({int(PROPORCAO_EXPORTACAO_ESTOQUE_PARCIAL * 100)}% do estoque disponível)"
            )
            criticas = [texto_ajuste if c == "Estoque insuficiente" else c for c in criticas]

    mantido_por_divergencia = (
        divergencia_preco and not criticas_estoque_status and manter_divergencia_preco
    )

    return True, " / ".join(criticas), mantido_por_divergencia, quantidade_ajustada


def calcular_linhas_critica(
    numero_pedido: str, itens, validacoes, manter_divergencia_preco: bool = False
) -> list[dict]:
    """Monta as linhas de crítica (mesmos dados usados na planilha de
    Crítica e no histórico de relatórios — ver `registrar_pedido_processado`
    em produtos_db.py) a partir de `avaliar_falta`/`preco_unitario_normalizado`.
    Função única pra não duplicar essa lógica em dois lugares (planilha e
    histórico): extraída de dentro de `criar_planilha_faltas`, que agora só
    monta a planilha a partir do que esta função devolve.

    Cada linha: cnpj, numero_pedido, codigo_acrus, ean, codigo_produto,
    descricao, quantidade_pedida, quantidade_atendida, quantidade (a falta
    = quantidade_pedida - quantidade_atendida: 0 quando mantido_por_
    divergencia, o tanto que faltou quando ajustado_por_estoque, ou a
    quantidade cheia quando cortado inteiro), preco_pedido,
    valor_total_pedido, preco_tabela, valor_total_tabela, critica,
    mantido_por_divergencia, ajustado_por_estoque.

    valor_total_pedido/valor_total_tabela usam uma quantidade à parte da
    Falta exibida quando mantido_por_divergencia: o valor CHEIO do pedido
    (quantidade_pedida), não o da Falta (que é 0 nesse caso) — ver
    comentário no corpo da função.
    """
    linhas = []
    for item, validacao in zip(itens, validacoes):
        eh_falta, critica, mantido_por_divergencia, quantidade_ajustada = avaliar_falta(
            item, validacao, manter_divergencia_preco
        )
        if not eh_falta:
            continue

        ajustado_por_estoque = quantidade_ajustada is not None
        quantidade_pedida = item.get("quantidade")
        if ajustado_por_estoque:
            quantidade_atendida = quantidade_ajustada
        elif mantido_por_divergencia:
            quantidade_atendida = quantidade_pedida
        else:
            quantidade_atendida = 0

        # Falta = pedida - atendida em todos os casos: 0 quando mantido (100%
        # entregue), o tanto que faltou quando ajustado por estoque, e a
        # quantidade cheia quando cortado inteiro (atendida = 0).
        quantidade = (
            quantidade_pedida - quantidade_atendida
            if quantidade_pedida is not None
            else None
        )

        # Valor Total Pedido/Tabela usam uma quantidade separada da Falta
        # exibida: itens mantidos por divergência de preço são entregues
        # 100%, então o valor registrado continua sendo o valor CHEIO do
        # pedido (não o da Falta, que é 0 aqui) — senão a linha "zera" nos
        # relatórios agregados (Valor Bruto/Valor Líquido em /relatorios
        # dependem desse valor cheio pra reconstruir o total original sem
        # contar nada em dobro — ver valor_total_critica_liquida em
        # produtos_db.py).
        quantidade_valor = quantidade_pedida if mantido_por_divergencia else quantidade

        preco_pedido = item.get("preco_pedido")
        valor_total_pedido = (
            quantidade_valor * preco_pedido
            if quantidade_valor is not None and preco_pedido is not None
            else None
        )

        preco_tabela = preco_unitario_normalizado(validacao.get("preco_unitario"), validacao.get("embalagens") or [])
        valor_total_tabela = (
            quantidade_valor * preco_tabela
            if quantidade_valor is not None and preco_tabela is not None
            else None
        )

        linhas.append({
            "cnpj": item.get("cnpj", ""),
            "numero_pedido": numero_pedido,
            "codigo_acrus": item.get("codigo_acrus", ""),
            "ean": validacao.get("ean") or "",
            "codigo_produto": item.get("produto", ""),
            "descricao": validacao.get("descricao") or "",
            "quantidade_pedida": quantidade_pedida,
            "quantidade_atendida": quantidade_atendida,
            "quantidade": quantidade,
            "preco_pedido": preco_pedido,
            "valor_total_pedido": valor_total_pedido,
            "preco_tabela": preco_tabela,
            "valor_total_tabela": valor_total_tabela,
            "critica": critica,
            "mantido_por_divergencia": mantido_por_divergencia,
            "ajustado_por_estoque": ajustado_por_estoque,
        })

    return linhas


def criar_planilha_faltas(
    numero_pedido: str, itens, validacoes, manter_divergencia_preco: bool = False
) -> BytesIO:
    """Gera uma planilha com os itens em falta (ver avaliar_falta).

    Itens mantidos no pedido principal por decisão do usuário (ver
    `manter_divergencia_preco` em `avaliar_falta`) continuam aparecendo
    aqui também, como registro — com a linha pintada de amarelo em vez do
    padrão sem cor usado para os itens efetivamente cortados. Itens
    exportados com quantidade reduzida por estoque parcial (ver
    `quantidade_ajustada` em `avaliar_falta`) também aparecem aqui, com a
    quantidade ORIGINAL solicitada, pintados de laranja.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Críticas"
    ws.append(CABECALHO_FALTAS)
    _ajustar_largura_colunas_pelo_cabecalho(ws, CABECALHO_FALTAS)

    linhas = calcular_linhas_critica(numero_pedido, itens, validacoes, manter_divergencia_preco)
    for linha in linhas:
        ws.append(
            [
                linha["cnpj"],
                linha["numero_pedido"],
                linha["codigo_acrus"],
                linha["ean"],
                linha["codigo_produto"],
                linha["descricao"],
                linha["quantidade_pedida"],
                linha["quantidade_atendida"],
                linha["quantidade"],
                linha["preco_pedido"],
                linha["valor_total_pedido"],
                linha["preco_tabela"],
                linha["valor_total_tabela"],
                linha["critica"],
            ]
        )

        if linha["mantido_por_divergencia"] or linha["ajustado_por_estoque"]:
            linha_planilha = ws.max_row
            preenchimento = (
                PREENCHIMENTO_DIVERGENCIA_MANTIDA
                if linha["mantido_por_divergencia"]
                else PREENCHIMENTO_AJUSTE_ESTOQUE
            )
            for coluna in range(1, len(CABECALHO_FALTAS) + 1):
                ws.cell(row=linha_planilha, column=coluna).fill = preenchimento

    trim_empty_trailing_rows(ws)
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def gerar_nome_arquivo_pedido(
    numero_pedido: str, cnpj_cliente: str, nomes_existentes: set[str], razao_social: str = ""
) -> str:
    """Nome do arquivo de Pedido: Pedido_<numero do pedido>_<cnpj>_<razão
    social>.xlsx — mesmo padrão de `gerar_nome_arquivo_critica`: a razão
    social é omitida do nome (sem deixar um "_" sobrando no final) quando
    vier vazia ou ausente.
    """
    sufixo_razao_social = _sanitizar_para_nome_arquivo(razao_social or "")
    if sufixo_razao_social:
        nome_base = f"Pedido_{numero_pedido}_{cnpj_cliente}_{sufixo_razao_social}.xlsx"
    else:
        nome_base = f"Pedido_{numero_pedido}_{cnpj_cliente}.xlsx"

    nome_arquivo = nome_base
    contador = 1
    while nome_arquivo in nomes_existentes:
        nome_arquivo = f"{nome_base[:-len('.xlsx')]}_{contador}.xlsx"
        contador += 1

    nomes_existentes.add(nome_arquivo)
    return nome_arquivo


_RE_CARACTERES_INVALIDOS_ARQUIVO = re.compile(r'[\\/:*?"<>|]')


def _sanitizar_para_nome_arquivo(texto: str) -> str:
    """Remove caracteres inválidos em nome de arquivo do Windows
    (\\ / : * ? " < > |) e colapsa os espaços múltiplos que sobrarem no
    lugar deles — usado para incluir texto livre (ex.: razão social, que
    pode conter "/" como em "VANGUARDA S/A") no nome de um arquivo
    exportado sem quebrar o caminho no Windows.
    """
    texto = _RE_CARACTERES_INVALIDOS_ARQUIVO.sub(" ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def gerar_nome_arquivo_critica(numero_pedido: str, cnpj_cliente: str, razao_social: str = "") -> str:
    """Nome do arquivo de Crítica: Critica_<numero do pedido>_<cnpj>_<razão
    social>.xlsx — a razão social é omitida do nome (sem deixar um "_"
    sobrando no final) quando vier vazia ou ausente, ex.: cadastro sem
    essa extração ter dado certo para o pedido.
    """
    sufixo_razao_social = _sanitizar_para_nome_arquivo(razao_social or "")
    if sufixo_razao_social:
        return f"Critica_{numero_pedido}_{cnpj_cliente}_{sufixo_razao_social}.xlsx"
    return f"Critica_{numero_pedido}_{cnpj_cliente}.xlsx"
