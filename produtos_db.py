"""Cadastro de produtos e relação cliente -> tabela de preço, em SQLite.

Usado para validar itens do pedido contra o cadastro real (status ativo,
estoque disponível) antes de gerar a planilha final. Alimentado por dois
uploads periódicos: o export de produtos (Salesforce) e a relação entre
CNPJ do cliente e a tabela de preço que ele usa.
"""
import re
import sqlite3
from contextlib import closing
from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

import app_paths

DB_PATH = app_paths.DADOS_DIR / "produtos.db"

# Nome diferente do "backups/" já usado na raiz do projeto pra guardar
# snapshots de código antes de builds — esse aqui é especificamente cópias
# do produtos.db, pra não misturar os dois tipos de backup.
PASTA_BACKUPS_DB = app_paths.DADOS_DIR / "db_backups"
RETENCAO_BACKUPS_DB = 30

# Horário de Brasília, fixo (sem horário de verão desde 2019 — não há
# ambiguidade a tratar). Usado só para exibição/registro de quando algo
# aconteceu (atualizado_em); todo cálculo de "quanto tempo se passou" usa
# subtração entre datetimes com timezone, que dá o valor correto
# independentemente do fuso de cada lado.
FUSO_HORARIO_LOCAL = timezone(timedelta(hours=-3))


def _agora_local() -> str:
    return datetime.now(FUSO_HORARIO_LOCAL).isoformat()


# Além dessas horas sem reimportar o cadastro de produtos, o /processar
# recusa gerar pedidos (a checagem de estoque ficaria baseada em dado velho).
LIMITE_HORAS_CADASTRO_PRODUTOS = 1

COLUNAS_PRODUTOS = {
    "EAN": "ean",
    "ID Externo": "id_externo",
    "Nome do Produto": "nome_produto",
    "Conta Fabricante": "conta_fabricante",
    "Tabela de Preço": "tabela_preco",
    "Embalagem": "embalagem",
    "Quantidade da Embalagem": "qtd_embalagem",
    "Preço Unitário": "preco_unitario",
    "Qtd. em Estoque": "qtd_estoque",
    "Ativo": "ativo",
    "Local/Depósito": "local_deposito",
}


def _conectar() -> sqlite3.Connection:
    return sqlite3.connect(DB_PATH)


def inicializar_db() -> None:
    with closing(_conectar()) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS produtos (
                id_externo TEXT NOT NULL,
                tabela_preco TEXT NOT NULL,
                ean TEXT,
                nome_produto TEXT,
                conta_fabricante TEXT,
                embalagem TEXT,
                qtd_embalagem REAL,
                preco_unitario REAL,
                qtd_estoque REAL,
                ativo INTEGER,
                local_deposito TEXT,
                atualizado_em TEXT,
                PRIMARY KEY (id_externo, tabela_preco)
            )
            """
        )
        conn.execute("CREATE INDEX IF NOT EXISTS idx_produtos_ean ON produtos(ean)")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS clientes_tabela_preco (
                cnpj TEXT PRIMARY KEY,
                tabela_preco TEXT NOT NULL,
                atualizado_em TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS metadados_importacao (
                tipo TEXT PRIMARY KEY,
                atualizado_em TEXT NOT NULL,
                origem_criado_em TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS vendedores_cliente (
                cnpj TEXT NOT NULL,
                codigo_vendedor TEXT NOT NULL,
                nome_vendedor TEXT,
                atualizado_em TEXT,
                origem TEXT NOT NULL DEFAULT 'manual',
                PRIMARY KEY (cnpj, codigo_vendedor)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS condicoes_pagamento_cliente (
                cnpj TEXT NOT NULL,
                plpag TEXT NOT NULL,
                atualizado_em TEXT,
                PRIMARY KEY (cnpj, plpag)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS produtos_embalagens (
                id_externo TEXT NOT NULL,
                tipo_embalagem TEXT NOT NULL,
                fator_conversao REAL NOT NULL,
                atualizado_em TEXT,
                PRIMARY KEY (id_externo, tipo_embalagem)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS produtos_embalagens_correcoes (
                id_externo TEXT NOT NULL,
                tipo_embalagem TEXT NOT NULL,
                fator_conversao REAL NOT NULL,
                atualizado_em TEXT,
                PRIMARY KEY (id_externo, tipo_embalagem)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS produtos_de_para_cliente (
                cnpj_cliente TEXT NOT NULL,
                codigo_cliente TEXT NOT NULL,
                id_externo TEXT NOT NULL,
                atualizado_em TEXT,
                PRIMARY KEY (cnpj_cliente, codigo_cliente)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS pedidos_historico (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                numero_pedido TEXT NOT NULL,
                cnpj_cliente TEXT NOT NULL,
                razao_social TEXT,
                vendedor TEXT,
                condicao_pagamento TEXT,
                arquivo_origem TEXT,
                gerou_pedido INTEGER NOT NULL,
                gerou_critica INTEGER NOT NULL,
                valor_total_pedido REAL,
                valor_total_critica REAL,
                valor_total_critica_liquida REAL,
                processado_em TEXT NOT NULL
            )
            """
        )
        conn.execute("CREATE INDEX IF NOT EXISTS idx_pedidos_historico_numero ON pedidos_historico(numero_pedido)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_pedidos_historico_cnpj ON pedidos_historico(cnpj_cliente)")
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_pedidos_historico_processado_em ON pedidos_historico(processado_em)"
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS itens_historico (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                pedido_historico_id INTEGER NOT NULL REFERENCES pedidos_historico(id),
                origem TEXT NOT NULL,
                codigo_acrus TEXT,
                codigo_produto TEXT,
                ean TEXT,
                descricao TEXT,
                quantidade REAL,
                preco_unitario REAL,
                valor_total REAL,
                preco_tabela REAL,
                valor_total_tabela REAL,
                motivo_critica TEXT,
                quantidade_pedida REAL,
                quantidade_atendida REAL
            )
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_itens_historico_pedido ON itens_historico(pedido_historico_id)"
        )
        conn.commit()
        _migrar_coluna_origem_criado_em(conn)
        _migrar_colunas_quantidade_pedida_atendida(conn)
        _migrar_coluna_valor_total_critica_liquida(conn)
        _migrar_coluna_origem_vendedores_cliente(conn)


def _migrar_coluna_origem_criado_em(conn: sqlite3.Connection) -> None:
    """Adiciona origem_criado_em em bancos criados antes dessa coluna existir."""
    colunas = {linha[1] for linha in conn.execute("PRAGMA table_info(metadados_importacao)")}
    if "origem_criado_em" not in colunas:
        conn.execute("ALTER TABLE metadados_importacao ADD COLUMN origem_criado_em TEXT")
        conn.commit()


def _migrar_coluna_origem_vendedores_cliente(conn: sqlite3.Connection) -> None:
    """Adiciona origem em bancos criados antes dessa coluna existir — ver
    importar_vendedores_normalizados. Linhas já existentes recebem
    'manual' por segurança (não 'salesforce'): sem saber de onde vieram de
    verdade, é melhor protegê-las de uma reconciliação futura do que
    arriscar apagar um vendedor cadastrado manualmente antes dessa coluna
    existir. Uma sincronização legítima reconfirma como 'salesforce'
    naturalmente na próxima vez que trouxer esse mesmo vendedor.
    """
    colunas = {linha[1] for linha in conn.execute("PRAGMA table_info(vendedores_cliente)")}
    if "origem" not in colunas:
        conn.execute("ALTER TABLE vendedores_cliente ADD COLUMN origem TEXT NOT NULL DEFAULT 'manual'")
        conn.commit()


def _migrar_coluna_valor_total_critica_liquida(conn: sqlite3.Connection) -> None:
    """Adiciona valor_total_critica_liquida em bancos criados antes dessa
    coluna existir (ver registrar_pedido_processado)."""
    colunas = {linha[1] for linha in conn.execute("PRAGMA table_info(pedidos_historico)")}
    if "valor_total_critica_liquida" not in colunas:
        conn.execute("ALTER TABLE pedidos_historico ADD COLUMN valor_total_critica_liquida REAL")
        conn.commit()


def _migrar_colunas_quantidade_pedida_atendida(conn: sqlite3.Connection) -> None:
    """Adiciona quantidade_pedida/quantidade_atendida em bancos criados antes
    dessas colunas existirem."""
    colunas = {linha[1] for linha in conn.execute("PRAGMA table_info(itens_historico)")}
    if "quantidade_pedida" not in colunas:
        conn.execute("ALTER TABLE itens_historico ADD COLUMN quantidade_pedida REAL")
    if "quantidade_atendida" not in colunas:
        conn.execute("ALTER TABLE itens_historico ADD COLUMN quantidade_atendida REAL")
    conn.commit()


class ImportacaoDuplicadaError(ValueError):
    """A planilha enviada já foi importada antes (mesma ou mais antiga)."""


def _normalizar_cnpj(valor) -> str:
    return re.sub(r"\D", "", str(valor or ""))


def _normalizar_ativo(valor) -> int:
    if isinstance(valor, bool):
        return int(valor)
    if isinstance(valor, (int, float)):
        return int(bool(valor))
    texto = str(valor or "").strip().lower()
    return 1 if texto in {"true", "verdadeiro", "sim", "1", "ativo"} else 0


# Upsert por (id_externo, tabela_preco), compartilhado entre importar_produtos
# (planilha xlsx) e importar_produtos_normalizados (sincronização Salesforce).
_SQL_UPSERT_PRODUTO = """
    INSERT INTO produtos (id_externo, tabela_preco, ean, nome_produto, conta_fabricante,
                           embalagem, qtd_embalagem, preco_unitario, qtd_estoque, ativo,
                           local_deposito, atualizado_em)
    VALUES (:id_externo, :tabela_preco, :ean, :nome_produto, :conta_fabricante,
            :embalagem, :qtd_embalagem, :preco_unitario, :qtd_estoque, :ativo,
            :local_deposito, :atualizado_em)
    ON CONFLICT(id_externo, tabela_preco) DO UPDATE SET
        ean=excluded.ean,
        nome_produto=excluded.nome_produto,
        conta_fabricante=excluded.conta_fabricante,
        embalagem=excluded.embalagem,
        qtd_embalagem=excluded.qtd_embalagem,
        preco_unitario=excluded.preco_unitario,
        qtd_estoque=excluded.qtd_estoque,
        ativo=excluded.ativo,
        local_deposito=excluded.local_deposito,
        atualizado_em=excluded.atualizado_em
"""

_SQL_UPSERT_METADADOS_PRODUTOS = """
    INSERT INTO metadados_importacao (tipo, atualizado_em, origem_criado_em)
    VALUES ('produtos', ?, ?)
    ON CONFLICT(tipo) DO UPDATE SET
        atualizado_em=excluded.atualizado_em,
        origem_criado_em=COALESCE(excluded.origem_criado_em, metadados_importacao.origem_criado_em)
"""


def importar_produtos(conteudo_xlsx: bytes) -> int:
    """Lê o export de produtos (xlsx) e faz upsert por (ID Externo, Tabela de Preço).

    Antes de importar, compara o metadado "created" do arquivo com o do
    último arquivo importado (gravado no core.xml pela ferramenta que gerou
    o export). Planilha igual ou mais antiga que a já importada é recusada,
    para impedir reimportar a mesma exportação e "resetar" a checagem de
    validade sem dado novo de verdade. Se o arquivo não tiver esse metadado,
    a checagem é ignorada (não bloqueia).
    """
    wb = load_workbook(BytesIO(conteudo_xlsx), data_only=True, read_only=True)
    criado_em = wb.properties.created

    if criado_em is not None:
        with closing(_conectar()) as conn:
            linha = conn.execute(
                "SELECT origem_criado_em FROM metadados_importacao WHERE tipo = 'produtos'"
            ).fetchone()

        criado_em_anterior = (
            datetime.fromisoformat(linha[0]) if linha and linha[0] else None
        )

        if criado_em_anterior is not None:
            if criado_em == criado_em_anterior:
                raise ImportacaoDuplicadaError(
                    f"Esta planilha já foi importada (criada em {criado_em:%d/%m/%Y %H:%M})."
                )
            if criado_em < criado_em_anterior:
                raise ImportacaoDuplicadaError(
                    f"Esta planilha é mais antiga que a última importada "
                    f"(criada em {criado_em:%d/%m/%Y %H:%M}, última importação era de "
                    f"{criado_em_anterior:%d/%m/%Y %H:%M})."
                )

    ws = wb[wb.sheetnames[0]]

    linhas = ws.iter_rows(values_only=True)
    cabecalho = next(linhas, None)
    if cabecalho is None:
        raise ValueError("Planilha de produtos está vazia.")

    indices = {}
    for i, nome in enumerate(cabecalho):
        campo = COLUNAS_PRODUTOS.get((nome or "").strip())
        if campo:
            indices[campo] = i

    obrigatorios = {"id_externo", "tabela_preco"}
    faltando = obrigatorios - indices.keys()
    if faltando:
        raise ValueError(
            f"Colunas obrigatórias não encontradas no arquivo: {', '.join(sorted(faltando))}"
        )

    def valor(linha, campo):
        indice = indices.get(campo)
        return linha[indice] if indice is not None else None

    agora = _agora_local()
    total = 0

    with closing(_conectar()) as conn:
        for linha in linhas:
            id_externo = valor(linha, "id_externo")
            tabela_preco = valor(linha, "tabela_preco")
            if not id_externo or not tabela_preco:
                continue

            conn.execute(
                _SQL_UPSERT_PRODUTO,
                {
                    "id_externo": id_externo,
                    "tabela_preco": tabela_preco,
                    "ean": valor(linha, "ean"),
                    "nome_produto": valor(linha, "nome_produto"),
                    "conta_fabricante": valor(linha, "conta_fabricante"),
                    "embalagem": valor(linha, "embalagem"),
                    "qtd_embalagem": valor(linha, "qtd_embalagem"),
                    "preco_unitario": valor(linha, "preco_unitario"),
                    "qtd_estoque": valor(linha, "qtd_estoque"),
                    "ativo": _normalizar_ativo(valor(linha, "ativo")),
                    "local_deposito": valor(linha, "local_deposito"),
                    "atualizado_em": agora,
                },
            )
            total += 1

        if total > 0:
            # Só atualiza "última importação" quando algo de fato foi
            # gravado — senão uma planilha vazia/com colunas trocadas
            # marcaria o cadastro como "recém-atualizado" sem ter
            # atualizado nada, mascarando um cadastro desatualizado de
            # verdade (ver cadastro_produtos_desatualizado).
            conn.execute(
                _SQL_UPSERT_METADADOS_PRODUTOS,
                (agora, criado_em.isoformat() if criado_em is not None else None),
            )
        conn.commit()

    return total


# Acima dessa proporção de registros removidos numa reconciliação (ver
# _reconciliar_por_chave), a sincronização inteira é abortada em vez de
# aplicada — protege contra uma consulta SOQL customizada (editável em
# /config) acidentalmente mais estreita que o universo real, que senão
# apagaria a maior parte do cadastro de uma só vez. Só entra em vigor
# quando já havia pelo menos LIMITE_MINIMO_REGISTROS_PARA_GUARDA
# registros — não faz sentido (e atrapalha testes) para bases pequenas.
LIMITE_PROPORCAO_REMOCAO_SINCRONIZACAO = 0.5
LIMITE_MINIMO_REGISTROS_PARA_GUARDA = 5


def _reconciliar_por_chave(
    conn: sqlite3.Connection,
    tabela: str,
    colunas_chave: list[str],
    chaves_atuais: set[tuple],
    *,
    filtro_origem: str | None = None,
) -> int:
    """Remove de `tabela` as linhas cuja chave (`colunas_chave`) não está
    em `chaves_atuais` — chamada ao final de uma sincronização Salesforce,
    que sempre traz o estado completo e atual daquela entidade (as
    consultas de fábrica em salesforce/queries.py não são incrementais).
    O que não veio nesta sincronização não existe mais lá (produto
    desativado/removido, cliente que perdeu o catálogo de preços, etc.) —
    sem isso, esses registros ficavam órfãos no cadastro local pra sempre,
    sem nenhum aviso.

    Usa uma tabela temporária (droppada sozinha quando a conexão fecha,
    não precisa de limpeza manual) e `DELETE ... WHERE NOT EXISTS` em vez
    de um `NOT IN (?, ?, ...)` gigante — evita o limite de parâmetros do
    SQLite com milhares de produtos.

    `chaves_atuais` vazio nunca apaga nada (devolve 0) — um lote vazio não
    é reconciliável (ver chamadas: só ocorre quando total == 0).

    `filtro_origem`, quando informado, só remove linhas cuja coluna
    `origem` bata com esse valor — usado por `vendedores_cliente`
    (filtro_origem="salesforce") pra nunca apagar um vendedor cadastrado
    manualmente (ver importar_vendedores_normalizados), mesmo que ele não
    venha no lote da sincronização. As outras tabelas reconciliadas não
    têm coluna `origem` e nunca passam esse argumento.
    """
    if not chaves_atuais:
        return 0

    nomes_colunas = ", ".join(colunas_chave)
    placeholders = ", ".join("?" for _ in colunas_chave)
    conn.execute(f"CREATE TEMP TABLE _chaves_atuais ({nomes_colunas}, PRIMARY KEY ({nomes_colunas}))")
    conn.executemany(
        f"INSERT OR IGNORE INTO _chaves_atuais ({nomes_colunas}) VALUES ({placeholders})",
        list(chaves_atuais),
    )

    condicao = " AND ".join(f"{tabela}.{coluna} = _chaves_atuais.{coluna}" for coluna in colunas_chave)
    filtro_sql = f" AND {tabela}.origem = ?" if filtro_origem is not None else ""
    parametros = [filtro_origem] if filtro_origem is not None else []
    cursor = conn.execute(
        f"DELETE FROM {tabela} WHERE NOT EXISTS (SELECT 1 FROM _chaves_atuais WHERE {condicao}){filtro_sql}",
        parametros,
    )
    conn.execute("DROP TABLE _chaves_atuais")
    return cursor.rowcount


def _aplicar_guarda_reconciliacao(
    conn: sqlite3.Connection, tabela: str, removidos: int, total_antes: int, *, forcar: bool = False
) -> None:
    """Levanta ValueError (sem commitar nada — chamadora deve dar rollback
    antes) se `removidos` representa uma fração grande demais do cadastro
    existente. Ver LIMITE_PROPORCAO_REMOCAO_SINCRONIZACAO acima.

    `forcar=True` pula a checagem inteira — usado quando o usuário já viu o
    aviso (gerado numa tentativa anterior, sem `forcar`) e confirmou que
    quer remover mesmo assim (ex.: uma consulta SOQL customizada
    deliberadamente mais estreita que o cadastro atual, não um erro de
    configuração). Nunca pule essa checagem silenciosamente — só a pedido
    explícito do usuário, depois de ele ver a proporção que seria removida.
    """
    if forcar:
        return
    if total_antes < LIMITE_MINIMO_REGISTROS_PARA_GUARDA:
        return
    if removidos / total_antes <= LIMITE_PROPORCAO_REMOCAO_SINCRONIZACAO:
        return

    conn.rollback()
    raise ValueError(
        f"Sincronização de '{tabela}' abortada por segurança: removeria {removidos} de "
        f"{total_antes} registro(s) existente(s) ({removidos / total_antes:.0%}). "
        "A consulta SOQL usada pode estar incompleta ou mal configurada — "
        "nenhuma alteração foi salva."
    )


def importar_produtos_normalizados(
    linhas: list[dict], *, reconciliar: bool = False, forcar: bool = False
) -> tuple[int, int]:
    """Upsert de linhas já normalizadas, vindas da sincronização com o
    Salesforce (ver salesforce/sync.py). Cada linha usa as mesmas chaves de
    COLUNAS_PRODUTOS (id_externo, tabela_preco, ean, nome_produto, ...).

    Mesma tabela e mesma chave primária (id_externo, tabela_preco) do fluxo
    de importação por planilha; diferente dele, não há checagem de
    "planilha duplicada" (não se aplica a uma consulta ao vivo — cada
    sincronização já reflete o estado atual do Salesforce).

    `reconciliar=True` (só quando `linhas` representa o universo COMPLETO
    de produtos ativos no Salesforce, nunca um lote parcial) remove do
    cadastro quem não veio neste lote — ver _reconciliar_por_chave.
    `forcar=True` pula a trava de segurança que abortaria a sincronização
    se ela fosse remover uma fração grande demais do cadastro — ver
    _aplicar_guarda_reconciliacao.
    """
    agora = _agora_local()
    total = 0
    chaves_atuais: set[tuple] = set()

    with closing(_conectar()) as conn:
        for linha in linhas:
            id_externo = linha.get("id_externo")
            tabela_preco = linha.get("tabela_preco")
            if not id_externo or not tabela_preco:
                continue

            conn.execute(
                _SQL_UPSERT_PRODUTO,
                {
                    "id_externo": id_externo,
                    "tabela_preco": tabela_preco,
                    "ean": linha.get("ean"),
                    "nome_produto": linha.get("nome_produto"),
                    "conta_fabricante": linha.get("conta_fabricante"),
                    "embalagem": linha.get("embalagem"),
                    "qtd_embalagem": linha.get("qtd_embalagem"),
                    "preco_unitario": linha.get("preco_unitario"),
                    "qtd_estoque": linha.get("qtd_estoque"),
                    "ativo": _normalizar_ativo(linha.get("ativo")),
                    "local_deposito": linha.get("local_deposito"),
                    "atualizado_em": agora,
                },
            )
            chaves_atuais.add((id_externo, tabela_preco))
            total += 1

        removidos = 0
        if total > 0:
            if reconciliar:
                total_antes = conn.execute("SELECT COUNT(*) FROM produtos").fetchone()[0]
                removidos = _reconciliar_por_chave(conn, "produtos", ["id_externo", "tabela_preco"], chaves_atuais)
                _aplicar_guarda_reconciliacao(conn, "produtos", removidos, total_antes, forcar=forcar)

            # Mesmo motivo de importar_produtos: não marcar "recém-atualizado"
            # quando a sincronização não gravou nada (ex.: SOQL customizada
            # com erro/vazia) — isso mascararia um cadastro desatualizado.
            conn.execute(_SQL_UPSERT_METADADOS_PRODUTOS, (agora, None))
        conn.commit()

    return total, removidos


# Upsert por cnpj, compartilhado entre importar_clientes (planilha xlsx) e
# importar_clientes_normalizados (sincronização Salesforce).
_SQL_UPSERT_CLIENTE = """
    INSERT INTO clientes_tabela_preco (cnpj, tabela_preco, atualizado_em)
    VALUES (?, ?, ?)
    ON CONFLICT(cnpj) DO UPDATE SET
        tabela_preco=excluded.tabela_preco,
        atualizado_em=excluded.atualizado_em
"""


def importar_clientes(conteudo_xlsx: bytes) -> int:
    """Lê a relação CNPJ -> tabela de preço (xlsx) e faz upsert por CNPJ."""
    wb = load_workbook(BytesIO(conteudo_xlsx), data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]

    linhas = ws.iter_rows(values_only=True)
    cabecalho = next(linhas, None)
    if cabecalho is None:
        raise ValueError("Planilha de clientes está vazia.")

    indice_cnpj = next(
        (i for i, nome in enumerate(cabecalho) if nome and "CNPJ" in str(nome).upper()), None
    )
    indice_tabela = next(
        (i for i, nome in enumerate(cabecalho) if nome and "TABELA" in str(nome).upper()), None
    )

    if indice_cnpj is None or indice_tabela is None:
        raise ValueError(
            "Não foi possível identificar as colunas de CNPJ e Tabela de Preço no arquivo."
        )

    agora = _agora_local()
    total = 0

    with closing(_conectar()) as conn:
        for linha in linhas:
            cnpj = _normalizar_cnpj(linha[indice_cnpj])
            tabela = str(linha[indice_tabela] or "").strip()
            if not cnpj or not tabela:
                continue

            conn.execute(_SQL_UPSERT_CLIENTE, (cnpj, tabela, agora))
            total += 1

        conn.commit()

    return total


def importar_clientes_normalizados(
    linhas: list[dict], *, reconciliar: bool = False, forcar: bool = False
) -> tuple[int, int]:
    """Upsert de linhas já normalizadas ({"cnpj", "tabela_preco"}), vindas
    da sincronização com o Salesforce (ver salesforce/sync.py). Mesma
    tabela e mesma chave primária (cnpj) do fluxo de importação por
    planilha — sem checagem de duplicidade (não se aplica a uma consulta
    ao vivo).

    `reconciliar=True` (só quando `linhas` representa o universo COMPLETO
    de clientes no Salesforce, nunca um lote parcial) remove do cadastro
    quem não veio neste lote — ver _reconciliar_por_chave. `forcar=True`
    pula a trava de segurança — ver _aplicar_guarda_reconciliacao.
    """
    agora = _agora_local()
    total = 0
    chaves_atuais: set[tuple] = set()

    with closing(_conectar()) as conn:
        for linha in linhas:
            cnpj = _normalizar_cnpj(linha.get("cnpj"))
            tabela = str(linha.get("tabela_preco") or "").strip()
            if not cnpj or not tabela:
                continue

            conn.execute(_SQL_UPSERT_CLIENTE, (cnpj, tabela, agora))
            chaves_atuais.add((cnpj,))
            total += 1

        removidos = 0
        if total > 0 and reconciliar:
            total_antes = conn.execute("SELECT COUNT(*) FROM clientes_tabela_preco").fetchone()[0]
            removidos = _reconciliar_por_chave(conn, "clientes_tabela_preco", ["cnpj"], chaves_atuais)
            _aplicar_guarda_reconciliacao(conn, "clientes_tabela_preco", removidos, total_antes, forcar=forcar)

        conn.commit()

    return total, removidos


# Upsert por (cnpj, codigo_vendedor) — alimentado tanto pela sincronização
# com o Salesforce quanto pelo cadastro manual (POST /api/vendedores, ver
# importar_vendedores_normalizados). "origem" grava de qual dos dois veio
# a escrita mais recente (a sincronização sempre manda 'salesforce', o
# cadastro manual sempre manda 'manual') — é o que permite a reconciliação
# (ver _reconciliar_por_chave) nunca apagar um vendedor cadastrado à mão.
_SQL_UPSERT_VENDEDOR = """
    INSERT INTO vendedores_cliente (cnpj, codigo_vendedor, nome_vendedor, atualizado_em, origem)
    VALUES (?, ?, ?, ?, ?)
    ON CONFLICT(cnpj, codigo_vendedor) DO UPDATE SET
        nome_vendedor=excluded.nome_vendedor,
        atualizado_em=excluded.atualizado_em,
        origem=excluded.origem
"""


def importar_vendedores_normalizados(
    linhas: list[dict], *, reconciliar: bool = False, forcar: bool = False, origem: str = "manual"
) -> tuple[int, int]:
    """Upsert de linhas já normalizadas ({"cnpj", "codigo_vendedor",
    "nome_vendedor"}), vindas da sincronização com o Salesforce OU do
    cadastro manual. Um cliente pode ter vários vendedores — chave
    primária (cnpj, codigo_vendedor).

    `reconciliar=True` remove do cadastro quem não veio neste lote (ver
    _reconciliar_por_chave) — só pode ser usado quando `linhas` é o
    universo COMPLETO de vendedores por cliente do Salesforce. A rota de
    cadastro manual de vendedor (`POST /api/vendedores`, em web_app.py)
    chama esta função com um lote parcial (só o vendedor novo) e por isso
    **nunca** passa `reconciliar=True` — faria isso apagar todos os outros
    vendedores dos CNPJs envolvidos. `forcar=True` pula a trava de
    segurança — ver _aplicar_guarda_reconciliacao.

    `origem` ('salesforce' ou 'manual', default 'manual') marca a origem
    de quem gravou essa linha — a sincronização Salesforce sempre passa
    `origem="salesforce"` explicitamente; o cadastro manual usa o default.
    A reconciliação só remove linhas com origem='salesforce': um vendedor
    cadastrado manualmente nunca é apagado por uma sincronização, mesmo
    que não venha no lote dela — ver _reconciliar_por_chave.
    """
    agora = _agora_local()
    total = 0
    chaves_atuais: set[tuple] = set()

    with closing(_conectar()) as conn:
        for linha in linhas:
            cnpj = _normalizar_cnpj(linha.get("cnpj"))
            codigo_vendedor = str(linha.get("codigo_vendedor") or "").strip()
            if not cnpj or not codigo_vendedor:
                continue

            conn.execute(
                _SQL_UPSERT_VENDEDOR,
                (cnpj, codigo_vendedor, linha.get("nome_vendedor"), agora, origem),
            )
            chaves_atuais.add((cnpj, codigo_vendedor))
            total += 1

        removidos = 0
        if total > 0 and reconciliar:
            total_antes = conn.execute(
                "SELECT COUNT(*) FROM vendedores_cliente WHERE origem = 'salesforce'"
            ).fetchone()[0]
            removidos = _reconciliar_por_chave(
                conn, "vendedores_cliente", ["cnpj", "codigo_vendedor"], chaves_atuais,
                filtro_origem="salesforce",
            )
            _aplicar_guarda_reconciliacao(conn, "vendedores_cliente", removidos, total_antes, forcar=forcar)

        conn.commit()

    return total, removidos


def listar_vendedores(cnpj: str) -> list[dict]:
    """Vendedores disponíveis para um cliente, ordenados pelo código."""
    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            "SELECT codigo_vendedor, nome_vendedor FROM vendedores_cliente "
            "WHERE cnpj = ? ORDER BY codigo_vendedor",
            (_normalizar_cnpj(cnpj),),
        ).fetchall()

    return [
        {"codigo_vendedor": linha["codigo_vendedor"], "nome_vendedor": linha["nome_vendedor"]}
        for linha in linhas
    ]


def listar_vendedores_varios(cnpjs: list[str]) -> list[dict]:
    """Vendedores disponíveis para um grupo de CNPJs (filiais da mesma raiz
    processadas no mesmo lote — ver `identificar_pedidos` em `web_app.py`),
    combinando as opções de todas eles. Um código de vendedor cadastrado em
    mais de uma filial do grupo aparece uma única vez.
    """
    cnpjs_normalizados = sorted({_normalizar_cnpj(cnpj) for cnpj in cnpjs if cnpj})
    if not cnpjs_normalizados:
        return []

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        placeholders = ",".join("?" for _ in cnpjs_normalizados)
        linhas = conn.execute(
            f"SELECT codigo_vendedor, nome_vendedor FROM vendedores_cliente "
            f"WHERE cnpj IN ({placeholders}) ORDER BY codigo_vendedor",
            cnpjs_normalizados,
        ).fetchall()

    vendedores = {}
    for linha in linhas:
        vendedores.setdefault(linha["codigo_vendedor"], linha["nome_vendedor"])

    return [
        {"codigo_vendedor": codigo, "nome_vendedor": nome}
        for codigo, nome in sorted(vendedores.items())
    ]


# Upsert por (cnpj, plpag), alimentado pela sincronização com o Salesforce
# (ver salesforce/sync.py e a query de condições de pagamento por cliente).
_SQL_UPSERT_CONDICAO_PAGAMENTO = """
    INSERT INTO condicoes_pagamento_cliente (cnpj, plpag, atualizado_em)
    VALUES (?, ?, ?)
    ON CONFLICT(cnpj, plpag) DO UPDATE SET
        atualizado_em=excluded.atualizado_em
"""


def importar_condicoes_pagamento_normalizadas(
    linhas: list[dict], *, reconciliar: bool = False, forcar: bool = False
) -> tuple[int, int]:
    """Upsert de linhas já normalizadas ({"cnpj", "plpag"}), vindas da
    sincronização com o Salesforce. Um cliente pode ter várias condições de
    pagamento — chave primária (cnpj, plpag). `plpag` é o valor de `Name`
    tal como veio do Salesforce, sem nenhum parsing: é o mesmo valor exibido
    no seletor do modal e gravado na coluna "Condição de Pagamento" da
    planilha.

    `reconciliar=True` (só quando `linhas` representa o universo COMPLETO
    de condições de pagamento do Salesforce, nunca um lote parcial) remove
    do cadastro quem não veio neste lote — ver _reconciliar_por_chave.
    `forcar=True` pula a trava de segurança — ver _aplicar_guarda_reconciliacao.
    """
    agora = _agora_local()
    total = 0
    chaves_atuais: set[tuple] = set()

    with closing(_conectar()) as conn:
        for linha in linhas:
            cnpj = _normalizar_cnpj(linha.get("cnpj"))
            plpag = str(linha.get("plpag") or "").strip()
            if not cnpj or not plpag:
                continue

            conn.execute(_SQL_UPSERT_CONDICAO_PAGAMENTO, (cnpj, plpag, agora))
            chaves_atuais.add((cnpj, plpag))
            total += 1

        removidos = 0
        if total > 0 and reconciliar:
            total_antes = conn.execute("SELECT COUNT(*) FROM condicoes_pagamento_cliente").fetchone()[0]
            removidos = _reconciliar_por_chave(
                conn, "condicoes_pagamento_cliente", ["cnpj", "plpag"], chaves_atuais
            )
            _aplicar_guarda_reconciliacao(
                conn, "condicoes_pagamento_cliente", removidos, total_antes, forcar=forcar
            )

        conn.commit()

    return total, removidos


def _sem_bonificacao(plpag: str) -> bool:
    """Condições com "bonificação" no nome (com ou sem acento, em qualquer
    posição do texto) não são condições de pagamento reais selecionáveis
    pelo usuário. O filtro é feito em Python, não em SQL: UPPER() do SQLite
    não trata acentos corretamente, então um filtro via LIKE não pegaria
    "bonificação" com cedilha/til de forma confiável.
    """
    return "BONIFICACAO" not in plpag.upper() and "BONIFICAÇÃO" not in plpag.upper()


def listar_condicoes_pagamento(cnpj: str) -> list[str]:
    """Condições de pagamento (plpag) disponíveis para um cliente, ordenadas."""
    with closing(_conectar()) as conn:
        linhas = conn.execute(
            "SELECT plpag FROM condicoes_pagamento_cliente WHERE cnpj = ? ORDER BY plpag",
            (_normalizar_cnpj(cnpj),),
        ).fetchall()

    return [linha[0] for linha in linhas if _sem_bonificacao(linha[0])]


def listar_condicoes_pagamento_varios(cnpjs: list[str]) -> list[str]:
    """Condições de pagamento disponíveis para um grupo de CNPJs (filiais da
    mesma raiz processadas no mesmo lote), combinando as opções de todas
    elas, sem repetir uma condição cadastrada em mais de uma filial.
    """
    cnpjs_normalizados = sorted({_normalizar_cnpj(cnpj) for cnpj in cnpjs if cnpj})
    if not cnpjs_normalizados:
        return []

    with closing(_conectar()) as conn:
        placeholders = ",".join("?" for _ in cnpjs_normalizados)
        linhas = conn.execute(
            f"SELECT DISTINCT plpag FROM condicoes_pagamento_cliente "
            f"WHERE cnpj IN ({placeholders}) ORDER BY plpag",
            cnpjs_normalizados,
        ).fetchall()

    return [linha[0] for linha in linhas if _sem_bonificacao(linha[0])]


# Upsert por (id_externo, tipo_embalagem), alimentado pela sincronização
# com o Salesforce (todas as linhas de cgcloud__Units_of_Measure__r de cada
# produto, não só a primeira — ver salesforce/sync.py).
_SQL_UPSERT_EMBALAGEM = """
    INSERT INTO produtos_embalagens (id_externo, tipo_embalagem, fator_conversao, atualizado_em)
    VALUES (?, ?, ?, ?)
    ON CONFLICT(id_externo, tipo_embalagem) DO UPDATE SET
        fator_conversao=excluded.fator_conversao,
        atualizado_em=excluded.atualizado_em
"""


def importar_embalagens_produtos(linhas: list[dict]) -> int:
    """Upsert de linhas já normalizadas ({"id_externo", "tipo_embalagem",
    "fator_conversao"}), vindas da sincronização com o Salesforce. Um
    produto pode ter várias embalagens (CT, CX, UN, DZ...) — chave primária
    (id_externo, tipo_embalagem). `fator_conversao` é quantas unidades (UN)
    cabem naquele tipo de embalagem — ver `pedido_parser.escolher_embalagem_exportacao`.
    """
    agora = _agora_local()
    total = 0

    with closing(_conectar()) as conn:
        for linha in linhas:
            id_externo = str(linha.get("id_externo") or "").strip()
            tipo_embalagem = str(linha.get("tipo_embalagem") or "").strip().upper()
            fator_conversao = linha.get("fator_conversao")
            if not id_externo or not tipo_embalagem or fator_conversao in (None, ""):
                continue

            try:
                fator_conversao = float(fator_conversao)
            except (TypeError, ValueError):
                continue

            conn.execute(_SQL_UPSERT_EMBALAGEM, (id_externo, tipo_embalagem, fator_conversao, agora))
            total += 1

        conn.commit()

    return total


def _embalagens_mescladas(conn: sqlite3.Connection, id_externo: str) -> dict[str, dict]:
    """Uma entrada por tipo de embalagem de um produto, cruzando o valor
    sincronizado do Salesforce (`produtos_embalagens`) com a correção
    manual (`produtos_embalagens_correcoes`), quando existir.

    A correção manual tem SEMPRE prioridade sobre o valor sincronizado —
    é o mecanismo de corrigir embalagens com fator errado vindo do
    Salesforce (ver DOCUMENTACAO_TECNICA.md) sem que a próxima
    sincronização apague a correção, já que `importar_embalagens_produtos`
    só escreve em `produtos_embalagens`, nunca em `produtos_embalagens_correcoes`.

    Dict por `tipo_embalagem` -> {"fator_sincronizado", "fator_corrigido",
    "fator_efetivo"} (os dois primeiros podem ser `None` quando só existem
    num dos dois lados).
    """
    sincronizadas = conn.execute(
        "SELECT tipo_embalagem, fator_conversao FROM produtos_embalagens WHERE id_externo = ?",
        (id_externo,),
    ).fetchall()
    corrigidas = conn.execute(
        "SELECT tipo_embalagem, fator_conversao FROM produtos_embalagens_correcoes WHERE id_externo = ?",
        (id_externo,),
    ).fetchall()

    mescladas: dict[str, dict] = {}
    for linha in sincronizadas:
        mescladas[linha["tipo_embalagem"]] = {"fator_sincronizado": linha["fator_conversao"], "fator_corrigido": None}
    for linha in corrigidas:
        entrada = mescladas.setdefault(
            linha["tipo_embalagem"], {"fator_sincronizado": None, "fator_corrigido": None}
        )
        entrada["fator_corrigido"] = linha["fator_conversao"]

    for entrada in mescladas.values():
        entrada["fator_efetivo"] = (
            entrada["fator_corrigido"] if entrada["fator_corrigido"] is not None else entrada["fator_sincronizado"]
        )

    return mescladas


def listar_embalagens(id_externo: str) -> list[dict]:
    """Embalagens EFETIVAS de um produto (valor sincronizado do Salesforce,
    substituído pela correção manual quando existir — ver
    `_embalagens_mescladas`/`salvar_correcao_embalagem`), ordenadas pelo
    fator de conversão (a menor primeiro) — conveniente para
    `pedido_parser.escolher_embalagem_exportacao`, que sempre prefere a
    menor embalagem entre as candidatas.
    """
    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        mescladas = _embalagens_mescladas(conn, id_externo)

    linhas = [
        {"tipo_embalagem": tipo, "fator_conversao": entrada["fator_efetivo"]}
        for tipo, entrada in mescladas.items()
    ]
    linhas.sort(key=lambda linha: linha["fator_conversao"])
    return linhas


def listar_embalagens_detalhadas(id_externo: str) -> list[dict]:
    """Visão completa (sincronizado + corrigido + efetivo) de cada
    embalagem de um produto — alimenta a tela de correção de anomalias
    (/cadastro/embalagens), que mostra o valor vindo do Salesforce ao lado
    do valor corrigido manualmente (ver `salvar_correcao_embalagem`).
    """
    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        mescladas = _embalagens_mescladas(conn, id_externo)

    linhas = [
        {
            "tipo_embalagem": tipo,
            "fator_sincronizado": entrada["fator_sincronizado"],
            "fator_corrigido": entrada["fator_corrigido"],
            "fator_efetivo": entrada["fator_efetivo"],
        }
        for tipo, entrada in mescladas.items()
    ]
    linhas.sort(key=lambda linha: linha["fator_efetivo"])
    return linhas


def salvar_correcao_embalagem(id_externo: str, tipo_embalagem: str, fator_conversao) -> None:
    """Grava uma correção manual para o fator de conversão de uma
    embalagem de um produto — usada quando o dado sincronizado do
    Salesforce está errado (ex.: DZ cadastrado com fator 1 em vez de 12).

    Tem prioridade sobre o valor sincronizado (ver `_embalagens_mescladas`)
    e nunca é apagada por uma sincronização futura — só por outra correção
    manual, ou removida via `remover_correcao_embalagem`. Levanta
    `ValueError` com mensagem amigável quando os dados não são válidos.
    """
    id_externo = str(id_externo or "").strip()
    tipo_embalagem = str(tipo_embalagem or "").strip().upper()
    if not id_externo:
        raise ValueError("Informe o código do produto (Ref).")
    if not tipo_embalagem:
        raise ValueError("Informe o tipo de embalagem.")

    try:
        fator_conversao = float(fator_conversao)
    except (TypeError, ValueError):
        raise ValueError("Fator de conversão inválido.")
    if fator_conversao <= 0:
        raise ValueError("Fator de conversão deve ser maior que zero.")

    agora = _agora_local()
    with closing(_conectar()) as conn:
        conn.execute(
            """
            INSERT INTO produtos_embalagens_correcoes (id_externo, tipo_embalagem, fator_conversao, atualizado_em)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(id_externo, tipo_embalagem) DO UPDATE SET
                fator_conversao=excluded.fator_conversao,
                atualizado_em=excluded.atualizado_em
            """,
            (id_externo, tipo_embalagem, fator_conversao, agora),
        )
        conn.commit()


def remover_correcao_embalagem(id_externo: str, tipo_embalagem: str) -> None:
    """Remove a correção manual de uma embalagem, revertendo ao valor
    sincronizado do Salesforce (ou removendo a embalagem por completo, se
    ela só existia como correção manual, sem contrapartida sincronizada).
    """
    id_externo = str(id_externo or "").strip()
    tipo_embalagem = str(tipo_embalagem or "").strip().upper()
    with closing(_conectar()) as conn:
        conn.execute(
            "DELETE FROM produtos_embalagens_correcoes WHERE id_externo = ? AND tipo_embalagem = ?",
            (id_externo, tipo_embalagem),
        )
        conn.commit()


def importar_correcoes_embalagem_remotas(linhas: list[dict], *, forcar: bool = False) -> tuple[int, int]:
    """Upsert de correções de embalagem vindas do servidor central (ver
    servidor_correcoes_cliente.listar_correcoes_embalagem_remoto) —
    `{"id_externo", "tipo_embalagem", "fator_conversao"}` por linha.

    Diferente da sincronização Salesforce (que mistura dado sincronizado
    com correção manual em tabelas separadas), aqui a tabela
    `produtos_embalagens_correcoes` passa a ser alimentada SÓ por essa
    sincronização — qualquer correção só local, feita antes de configurar
    o servidor central, é substituída/removida pra tudo ficar igual ao
    que está publicado. Por isso sempre reconcilia (remove quem não veio
    nesta lista), com a mesma trava de segurança das sincronizações
    Salesforce — `forcar=True` pula a trava.
    """
    agora = _agora_local()
    total = 0
    chaves_atuais: set[tuple] = set()

    with closing(_conectar()) as conn:
        for linha in linhas:
            id_externo = str(linha.get("id_externo") or "").strip()
            tipo_embalagem = str(linha.get("tipo_embalagem") or "").strip().upper()
            if not id_externo or not tipo_embalagem:
                continue

            conn.execute(
                """
                INSERT INTO produtos_embalagens_correcoes (id_externo, tipo_embalagem, fator_conversao, atualizado_em)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(id_externo, tipo_embalagem) DO UPDATE SET
                    fator_conversao=excluded.fator_conversao,
                    atualizado_em=excluded.atualizado_em
                """,
                (id_externo, tipo_embalagem, linha.get("fator_conversao"), agora),
            )
            chaves_atuais.add((id_externo, tipo_embalagem))
            total += 1

        removidos = 0
        if total > 0:
            total_antes = conn.execute("SELECT COUNT(*) FROM produtos_embalagens_correcoes").fetchone()[0]
            removidos = _reconciliar_por_chave(
                conn, "produtos_embalagens_correcoes", ["id_externo", "tipo_embalagem"], chaves_atuais,
            )
            _aplicar_guarda_reconciliacao(conn, "produtos_embalagens_correcoes", removidos, total_antes, forcar=forcar)

        conn.commit()

    return total, removidos


def salvar_de_para_cliente(cnpj_cliente: str, codigo_cliente: str, id_externo: str) -> None:
    """Grava/atualiza um de/para entre o código do produto no sistema do
    CLIENTE (ex.: "Seq" do PDF "Pedido de Compras", ou "Produto" do
    e-mail — ver `codigo_acrus` em pedido_parser.py) e o `id_externo`
    (Ref completa, ex.: "0502-ME0009999") do nosso cadastro.

    Cada cliente numera do seu próprio jeito — por isso a chave é
    `(cnpj_cliente, codigo_cliente)`, não só o código sozinho. Tem
    prioridade ABSOLUTA sobre a referência extraída do e-mail/PDF (ver
    `resolver_itens_com_detalhes`) e nunca é apagado por uma
    sincronização futura — só por outro de/para, ou removido via
    `remover_de_para_cliente`. Levanta `ValueError` com mensagem
    amigável quando os dados não são válidos.
    """
    cnpj_cliente = _normalizar_cnpj(cnpj_cliente)
    codigo_cliente = str(codigo_cliente or "").strip()
    id_externo = str(id_externo or "").strip()
    if not cnpj_cliente:
        raise ValueError("Informe o CNPJ do cliente.")
    if not codigo_cliente:
        raise ValueError("Informe o código do produto no sistema do cliente.")
    if not id_externo:
        raise ValueError("Informe o produto do nosso cadastro (Ref ou EAN).")

    agora = _agora_local()
    with closing(_conectar()) as conn:
        conn.execute(
            """
            INSERT INTO produtos_de_para_cliente (cnpj_cliente, codigo_cliente, id_externo, atualizado_em)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(cnpj_cliente, codigo_cliente) DO UPDATE SET
                id_externo=excluded.id_externo,
                atualizado_em=excluded.atualizado_em
            """,
            (cnpj_cliente, codigo_cliente, id_externo, agora),
        )
        conn.commit()


def remover_de_para_cliente(cnpj_cliente: str, codigo_cliente: str) -> None:
    """Remove um de/para entre código do cliente e produto — o item volta
    a ser resolvido só pela referência extraída do e-mail/PDF."""
    cnpj_cliente = _normalizar_cnpj(cnpj_cliente)
    codigo_cliente = str(codigo_cliente or "").strip()
    with closing(_conectar()) as conn:
        conn.execute(
            "DELETE FROM produtos_de_para_cliente WHERE cnpj_cliente = ? AND codigo_cliente = ?",
            (cnpj_cliente, codigo_cliente),
        )
        conn.commit()


def importar_de_para_cliente_remoto(linhas: list[dict], *, forcar: bool = False) -> tuple[int, int]:
    """Upsert de de/paras vindos do servidor central (ver
    servidor_correcoes_cliente.listar_de_para_cliente_remoto) —
    `{"cnpj_cliente", "codigo_cliente", "id_externo"}` por linha.

    Mesmo raciocínio de `importar_correcoes_embalagem_remotas`:
    `produtos_de_para_cliente` passa a ser alimentada só por essa
    sincronização, então sempre reconcilia (remove quem não veio nesta
    lista) com a mesma trava de segurança — `forcar=True` pula a trava.
    """
    agora = _agora_local()
    total = 0
    chaves_atuais: set[tuple] = set()

    with closing(_conectar()) as conn:
        for linha in linhas:
            cnpj_cliente = _normalizar_cnpj(linha.get("cnpj_cliente"))
            codigo_cliente = str(linha.get("codigo_cliente") or "").strip()
            id_externo = str(linha.get("id_externo") or "").strip()
            if not cnpj_cliente or not codigo_cliente or not id_externo:
                continue

            conn.execute(
                """
                INSERT INTO produtos_de_para_cliente (cnpj_cliente, codigo_cliente, id_externo, atualizado_em)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(cnpj_cliente, codigo_cliente) DO UPDATE SET
                    id_externo=excluded.id_externo,
                    atualizado_em=excluded.atualizado_em
                """,
                (cnpj_cliente, codigo_cliente, id_externo, agora),
            )
            chaves_atuais.add((cnpj_cliente, codigo_cliente))
            total += 1

        removidos = 0
        if total > 0:
            total_antes = conn.execute("SELECT COUNT(*) FROM produtos_de_para_cliente").fetchone()[0]
            removidos = _reconciliar_por_chave(
                conn, "produtos_de_para_cliente", ["cnpj_cliente", "codigo_cliente"], chaves_atuais,
            )
            _aplicar_guarda_reconciliacao(conn, "produtos_de_para_cliente", removidos, total_antes, forcar=forcar)

        conn.commit()

    return total, removidos


def buscar_de_para_cliente(cnpj_cliente: str, codigo_cliente: str) -> str | None:
    """`id_externo` mapeado pra esse (cliente, código), ou None se não
    houver de/para cadastrado — usado por `resolver_itens_com_detalhes`.
    """
    cnpj_cliente = _normalizar_cnpj(cnpj_cliente)
    codigo_cliente = str(codigo_cliente or "").strip()
    if not cnpj_cliente or not codigo_cliente:
        return None

    with closing(_conectar()) as conn:
        linha = conn.execute(
            "SELECT id_externo FROM produtos_de_para_cliente WHERE cnpj_cliente = ? AND codigo_cliente = ?",
            (cnpj_cliente, codigo_cliente),
        ).fetchone()

    return linha[0] if linha else None


def listar_de_para_cliente() -> list[dict]:
    """Todos os de/paras cadastrados, para a tela de gestão em
    "Embalagens" — mais recentes primeiro. Junta o nome do produto (se
    ele existir no cadastro, só pra conferência visual) e a razão social
    do cliente (se já tiver aparecido em algum pedido processado — ver
    `pedidos_historico` —, senão vem vazia)."""
    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            """
            SELECT
                dp.cnpj_cliente,
                dp.codigo_cliente,
                dp.id_externo,
                dp.atualizado_em,
                (
                    SELECT nome_produto FROM produtos
                    WHERE id_externo = dp.id_externo LIMIT 1
                ) AS nome_produto,
                (
                    SELECT razao_social FROM pedidos_historico
                    WHERE cnpj_cliente = dp.cnpj_cliente AND razao_social IS NOT NULL AND razao_social <> ''
                    ORDER BY processado_em DESC LIMIT 1
                ) AS razao_social_cliente
            FROM produtos_de_para_cliente dp
            ORDER BY dp.atualizado_em DESC
            """
        ).fetchall()

    return [dict(linha) for linha in linhas]


def buscar_produto_embalagens(busca: str) -> dict:
    """Dados para a tela de correção de embalagens (/cadastro/embalagens).

    `busca` pode ser a Ref completa (`id_externo`, ex.: "0502-ME0776830"),
    só o código sem o prefixo de filial (ex.: "ME0776830" — bate por
    sufixo, "%-ME0776830") OU o EAN do produto — tenta Ref completa e
    EAN primeiro (igualdade exata) e, se não encontrar nada, cai pro
    sufixo. É uma busca manual de conveniência pra quem está corrigindo o
    cadastro e só tem o código de barras ou a Ref "curta" em mãos — NÃO é
    o mesmo caso da resolução de itens de pedido (seção 3 da documentação
    técnica), onde o EAN do e-mail nunca é usado por ser um dado não
    confiável; aqui é o usuário digitando deliberadamente, não um
    fallback automático sobre dado de terceiro.

    Quando encontrado (por Ref completa, sufixo ou EAN), o `id_externo`
    devolvido é sempre a Ref CANÔNICA do cadastro — nunca o EAN ou o
    código sem prefixo digitado — porque é essa Ref que
    `salvar_correcao_embalagem`/`remover_correcao_embalagem` esperam como
    chave (a tela usa o `id_externo` da resposta, não o texto da busca,
    pra gravar a correção).

    Devolve nome do produto (se encontrado em `produtos`, só para
    confirmação visual de que a busca achou o produto certo — a correção
    pode ser salva mesmo sem o produto estar cadastrado) e a lista
    detalhada de embalagens (sincronizado + corrigido + efetivo, ver
    `listar_embalagens_detalhadas`).
    """
    busca = str(busca or "").strip()
    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linha_produto = conn.execute(
            "SELECT id_externo, nome_produto FROM produtos "
            "WHERE id_externo = ? OR ean = ? OR id_externo LIKE '%-' || ? "
            "ORDER BY (id_externo <> ?) LIMIT 1",
            (busca, busca, busca, busca),
        ).fetchone()

    id_externo = linha_produto["id_externo"] if linha_produto else busca

    return {
        "id_externo": id_externo,
        "encontrado": linha_produto is not None,
        "nome_produto": linha_produto["nome_produto"] if linha_produto else None,
        "embalagens": listar_embalagens_detalhadas(id_externo),
    }


def cadastro_disponivel() -> bool:
    with closing(_conectar()) as conn:
        (total,) = conn.execute("SELECT COUNT(*) FROM produtos").fetchone()
    return total > 0


def ultima_importacao_produtos() -> datetime | None:
    with closing(_conectar()) as conn:
        linha = conn.execute(
            "SELECT atualizado_em FROM metadados_importacao WHERE tipo = 'produtos'"
        ).fetchone()

    if linha is None:
        return None

    return datetime.fromisoformat(linha[0])


def cadastro_produtos_desatualizado(limite_horas: float | None = None) -> bool:
    """True se o cadastro de produtos nunca foi importado ou passou do limite de horas."""
    if limite_horas is None:
        limite_horas = LIMITE_HORAS_CADASTRO_PRODUTOS

    ultima = ultima_importacao_produtos()
    if ultima is None:
        return True

    horas_desde = (datetime.now(FUSO_HORARIO_LOCAL) - ultima).total_seconds() / 3600
    return horas_desde > limite_horas


def info_cadastro_produtos(limite_horas: float | None = None) -> dict:
    """Resumo do estado do cadastro de produtos, para exibir na UI."""
    if limite_horas is None:
        limite_horas = LIMITE_HORAS_CADASTRO_PRODUTOS

    ultima = ultima_importacao_produtos()

    if ultima is None:
        return {"ultima_importacao": None, "horas_desde": None, "desatualizado": True}

    horas_desde = (datetime.now(FUSO_HORARIO_LOCAL) - ultima).total_seconds() / 3600
    return {
        "ultima_importacao": ultima,
        "horas_desde": horas_desde,
        "desatualizado": horas_desde > limite_horas,
    }


def resolver_itens_com_detalhes(itens: list[dict], cnpj_cliente: str) -> list[dict]:
    """Resolve o status de cada item do pedido no cadastro.

    Ordem de busca por item: de/para do cliente (ver
    `salvar_de_para_cliente`) -> (Ref, tabela do cliente) -> Ref em
    qualquer tabela. Quando existe um de/para cadastrado pra esse
    `(cnpj_cliente, codigo_acrus)`, ele tem prioridade ABSOLUTA — mesmo
    que a Ref extraída do e-mail/PDF também resolva (pra um produto
    diferente ou não): o de/para é uma correção manual do usuário, igual
    em espírito à correção de embalagem, e sempre vence. O EAN que vem
    no e-mail do pedido NUNCA é usado para resolver o produto — é um
    dado não confiável (decisão de negócio); a Ref, normalizada por
    `pedido_parser.normalizar_referencia`, é a fonte de verdade padrão
    do código do produto quando não há de/para.

    Retorna uma lista alinhada com `itens`, cada entrada
    {"encontrado": bool, "ativo": bool|None, "estoque": float|None,
    "descricao": str|None, "preco_unitario": float|None, "ean": str|None,
    "id_externo": str|None, "embalagens": list[dict]}. O "ean" retornado é
    o do cadastro (produtos.ean), não o do e-mail. O "id_externo" é o
    código exato do cadastro que bateu com a Ref — quem gera a planilha
    deve gravar esse valor na coluna "Produto" (não o texto bruto extraído
    do e-mail), para a exportação nunca carregar um código de referência
    malformado mesmo quando a resolução deu certo. "embalagens" é a lista
    de `listar_embalagens(id_externo)` (vazia se o produto não tiver
    nenhuma embalagem cadastrada) — usada por
    `pedido_parser.escolher_embalagem_exportacao` para decidir Emb/Quantidade
    na planilha final.
    """
    resultados = []

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row

        tabela_cliente = None
        if cnpj_cliente:
            linha_cliente = conn.execute(
                "SELECT tabela_preco FROM clientes_tabela_preco WHERE cnpj = ?",
                (_normalizar_cnpj(cnpj_cliente),),
            ).fetchone()
            if linha_cliente:
                tabela_cliente = linha_cliente["tabela_preco"]

        for item in itens:
            produto = item.get("produto") or None

            codigo_cliente = item.get("codigo_acrus") or None
            if codigo_cliente and cnpj_cliente:
                linha_de_para = conn.execute(
                    "SELECT id_externo FROM produtos_de_para_cliente WHERE cnpj_cliente = ? AND codigo_cliente = ?",
                    (_normalizar_cnpj(cnpj_cliente), str(codigo_cliente).strip()),
                ).fetchone()
                if linha_de_para:
                    produto = linha_de_para["id_externo"]

            resultado = None

            if produto and tabela_cliente:
                resultado = conn.execute(
                    "SELECT id_externo, ativo, qtd_estoque, nome_produto, preco_unitario, ean "
                    "FROM produtos WHERE id_externo = ? AND tabela_preco = ?",
                    (produto, tabela_cliente),
                ).fetchone()

            if resultado is None and produto:
                # ORDER BY só pra ser determinístico — SQLite não garante
                # nenhuma ordem sem ele, e sem a tabela de preço do cliente
                # pra desambiguar, mais de uma linha pode bater com a Ref
                # (uma por tabela_preco). Sem isso, a linha escolhida (e o
                # preço/estoque que ela carrega) podia variar entre
                # execuções do mesmo pedido.
                resultado = conn.execute(
                    "SELECT id_externo, ativo, qtd_estoque, nome_produto, preco_unitario, ean "
                    "FROM produtos WHERE id_externo = ? ORDER BY tabela_preco LIMIT 1",
                    (produto,),
                ).fetchone()

            if resultado is None:
                resultados.append(
                    {
                        "encontrado": False,
                        "ativo": None,
                        "estoque": None,
                        "descricao": None,
                        "preco_unitario": None,
                        "ean": None,
                        "id_externo": None,
                        "embalagens": [],
                    }
                )
            else:
                mescladas = _embalagens_mescladas(conn, resultado["id_externo"])
                embalagens = sorted(
                    (
                        {"tipo_embalagem": tipo, "fator_conversao": entrada["fator_efetivo"]}
                        for tipo, entrada in mescladas.items()
                    ),
                    key=lambda linha: linha["fator_conversao"],
                )
                resultados.append(
                    {
                        "encontrado": True,
                        "ativo": bool(resultado["ativo"]),
                        "estoque": resultado["qtd_estoque"],
                        "descricao": resultado["nome_produto"],
                        "preco_unitario": resultado["preco_unitario"],
                        "ean": resultado["ean"],
                        "id_externo": resultado["id_externo"],
                        "embalagens": embalagens,
                    }
                )

    return resultados


def resolver_itens(itens: list[dict], cnpj_cliente: str) -> list[dict]:
    """Resolve os itens mantendo o retorno de status da API original."""
    resultados_detalhados = resolver_itens_com_detalhes(itens, cnpj_cliente)
    return [
        {
            "encontrado": resultado["encontrado"],
            "ativo": resultado["ativo"],
            "estoque": resultado["estoque"],
        }
        for resultado in resultados_detalhados
    ]


def registrar_pedido_processado(
    numero_pedido: str,
    cnpj_cliente: str,
    razao_social: str,
    vendedor: str,
    condicao_pagamento: str,
    arquivo_origem: str,
    itens_pedido: list[dict],
    itens_critica: list[dict],
) -> int:
    """Grava no histórico (usado só pelos relatórios em /relatorios, nunca
    para decidir o que vai no Pedido/Crítica — essa decisão já aconteceu
    antes de chegar aqui) o resultado de um pedido já processado.

    Reprocessar o mesmo pedido (mesmo `numero_pedido` + `cnpj_cliente`, a
    mesma chave usada em `gerar_nome_arquivo_pedido`/`gerar_nome_arquivo_critica`
    pra identificar um pedido) SUBSTITUI o registro anterior no histórico em
    vez de duplicar — evita inflar contagens/valores nos relatórios agregados
    (conferência/auditoria) quando o usuário reprocessa por engano ou pra
    corrigir vendedor/condição de pagamento. Só o processamento mais recente
    fica registrado.

    `itens_pedido`: dicts com codigo_acrus, codigo_produto, ean, descricao,
    quantidade, preco_unitario, valor_total — itens que foram pro Pedido.
    `itens_critica`: dicts no formato devolvido por
    `pedido_parser.calcular_linhas_critica` (codigo_acrus, codigo_produto,
    ean, descricao, quantidade, preco_pedido, valor_total_pedido,
    preco_tabela, valor_total_tabela, critica, mantido_por_divergencia).
    """
    valor_total_pedido = (
        sum((item.get("valor_total") or 0) for item in itens_pedido) if itens_pedido else None
    )
    valor_total_critica = (
        sum((item.get("valor_total_pedido") or 0) for item in itens_critica) if itens_critica else None
    )
    # Mesma soma, mas sem os itens mantidos por divergência de preço (ver
    # avaliar_falta em pedido_parser.py): esses são entregues 100% — ficam
    # registrados na Crítica só como aviso, não representam perda real.
    # Alimenta o card "Valor Líquido" em /relatorios (ver relatorio_pedidos).
    valor_total_critica_liquida = (
        sum(
            (item.get("valor_total_pedido") or 0)
            for item in itens_critica
            if not item.get("mantido_por_divergencia")
        )
        if itens_critica else None
    )

    with closing(_conectar()) as conn:
        pedidos_antigos = conn.execute(
            "SELECT id FROM pedidos_historico WHERE numero_pedido = ? AND cnpj_cliente = ?",
            (numero_pedido, cnpj_cliente),
        ).fetchall()
        for (pedido_antigo_id,) in pedidos_antigos:
            conn.execute("DELETE FROM itens_historico WHERE pedido_historico_id = ?", (pedido_antigo_id,))
            conn.execute("DELETE FROM pedidos_historico WHERE id = ?", (pedido_antigo_id,))

        cursor = conn.execute(
            """
            INSERT INTO pedidos_historico (
                numero_pedido, cnpj_cliente, razao_social, vendedor,
                condicao_pagamento, arquivo_origem, gerou_pedido, gerou_critica,
                valor_total_pedido, valor_total_critica, valor_total_critica_liquida, processado_em
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                numero_pedido, cnpj_cliente, razao_social, vendedor,
                condicao_pagamento, arquivo_origem,
                1 if itens_pedido else 0, 1 if itens_critica else 0,
                valor_total_pedido, valor_total_critica, valor_total_critica_liquida, _agora_local(),
            ),
        )
        pedido_historico_id = cursor.lastrowid

        for item in itens_pedido:
            conn.execute(
                """
                INSERT INTO itens_historico (
                    pedido_historico_id, origem, codigo_acrus, codigo_produto, ean,
                    descricao, quantidade, preco_unitario, valor_total
                ) VALUES (?, 'pedido', ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    pedido_historico_id, item.get("codigo_acrus"), item.get("codigo_produto"),
                    item.get("ean"), item.get("descricao"), item.get("quantidade"),
                    item.get("preco_unitario"), item.get("valor_total"),
                ),
            )

        for item in itens_critica:
            conn.execute(
                """
                INSERT INTO itens_historico (
                    pedido_historico_id, origem, codigo_acrus, codigo_produto, ean,
                    descricao, quantidade, preco_unitario, valor_total, preco_tabela,
                    valor_total_tabela, motivo_critica, quantidade_pedida, quantidade_atendida
                ) VALUES (?, 'critica', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    pedido_historico_id, item.get("codigo_acrus"), item.get("codigo_produto"),
                    item.get("ean"), item.get("descricao"), item.get("quantidade"),
                    item.get("preco_pedido"), item.get("valor_total_pedido"),
                    item.get("preco_tabela"), item.get("valor_total_tabela"), item.get("critica"),
                    item.get("quantidade_pedida"), item.get("quantidade_atendida"),
                ),
            )

        conn.commit()

    return pedido_historico_id


def _filtro_pedidos_historico(filtros: dict | None, alias: str = "ph") -> tuple[str, list]:
    """Monta a cláusula WHERE (sem o "WHERE") e os parâmetros a partir dos
    filtros aceitos pelos relatórios: data_inicio/data_fim (sobre
    processado_em, formato ISO — comparação textual funciona porque
    `_agora_local()` sempre grava no mesmo formato ISO 8601), numero_pedido
    e cnpj (ambos por igualdade exata), e cnpj_raiz (pelos 8 primeiros
    dígitos — mesma empresa, qualquer filial; ver `web_app._raiz_cnpj`).
    Reaproveitada por todas as queries de relatório que leem de
    `pedidos_historico` (direto ou via join).
    """
    filtros = filtros or {}
    condicoes = []
    parametros: list = []

    if filtros.get("data_inicio"):
        condicoes.append(f"{alias}.processado_em >= ?")
        parametros.append(filtros["data_inicio"])
    if filtros.get("data_fim"):
        # Até o fim do dia informado — "data_fim" chega só como data
        # (ex.: "2026-12-01"), sem isso o filtro excluiria o próprio dia.
        condicoes.append(f"{alias}.processado_em <= ?")
        parametros.append(f"{filtros['data_fim']}T23:59:59")
    if filtros.get("numero_pedido"):
        condicoes.append(f"{alias}.numero_pedido = ?")
        parametros.append(filtros["numero_pedido"])
    if filtros.get("cnpj"):
        condicoes.append(f"{alias}.cnpj_cliente = ?")
        parametros.append(filtros["cnpj"])
    if filtros.get("cnpj_raiz"):
        condicoes.append(f"substr({alias}.cnpj_cliente, 1, 8) = ?")
        parametros.append(_normalizar_cnpj(filtros["cnpj_raiz"])[:8])

    return " AND ".join(condicoes), parametros


def relatorio_criticas(filtros: dict | None = None) -> list[dict]:
    """Linha a linha dos itens cortados pra Crítica — numero do pedido,
    códigos (Acrus/Ref), descrição, quantidade e valor individual/total,
    preço já corrigido pela embalagem (ver `preco_unitario_normalizado`,
    gravado em `itens_historico.preco_tabela` no momento do processamento)."""
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")
    condicoes = ["ih.origem = 'critica'"]
    if clausula:
        condicoes.append(clausula)
    if filtros and filtros.get("produto"):
        condicoes.append("(ih.codigo_produto LIKE ? OR ih.codigo_acrus LIKE ? OR ih.descricao LIKE ?)")
        termo = f"%{filtros['produto']}%"
        parametros.extend([termo, termo, termo])

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                ph.numero_pedido, ph.cnpj_cliente, ph.razao_social, ph.processado_em,
                ih.codigo_acrus, ih.codigo_produto, ih.ean, ih.descricao, ih.quantidade,
                ih.preco_unitario AS preco_pedido, ih.valor_total AS valor_total_pedido,
                ih.preco_tabela, ih.valor_total_tabela, ih.motivo_critica,
                ih.quantidade_pedida, ih.quantidade_atendida
            FROM itens_historico ih
            JOIN pedidos_historico ph ON ph.id = ih.pedido_historico_id
            WHERE {" AND ".join(condicoes)}
            ORDER BY ph.processado_em DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def relatorio_pedidos(filtros: dict | None = None) -> list[dict]:
    """Um registro por pedido processado — número, cliente, vendedor,
    condição de pagamento e se gerou Pedido/Crítica (ou os dois).

    Também aceita o filtro "produto" (não coberto por
    `_filtro_pedidos_historico`, que só lida com colunas da própria
    `pedidos_historico`) — um EXISTS contra `itens_historico` em vez de
    JOIN direto, pra não duplicar a linha do pedido quando mais de um item
    dele bate com a busca.
    """
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")
    condicoes = [clausula] if clausula else []

    if filtros and filtros.get("produto"):
        condicoes.append(
            "EXISTS ("
            "SELECT 1 FROM itens_historico ih WHERE ih.pedido_historico_id = ph.id "
            "AND (ih.codigo_produto LIKE ? OR ih.codigo_acrus LIKE ? OR ih.descricao LIKE ?)"
            ")"
        )
        termo = f"%{filtros['produto']}%"
        parametros.extend([termo, termo, termo])

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                numero_pedido, cnpj_cliente, razao_social, vendedor, condicao_pagamento,
                gerou_pedido, gerou_critica, valor_total_pedido, valor_total_critica,
                valor_total_critica_liquida, arquivo_origem, processado_em
            FROM pedidos_historico AS ph
            {"WHERE " + " AND ".join(condicoes) if condicoes else ""}
            ORDER BY processado_em DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def relatorio_clientes(filtros: dict | None = None) -> list[dict]:
    """Agregado por cliente (razão social) — total de pedidos, valor total
    pedido e valor total perdido pra crítica."""
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                cnpj_cliente, razao_social,
                COUNT(*) AS total_pedidos,
                SUM(COALESCE(valor_total_pedido, 0)) AS valor_total_pedido,
                SUM(COALESCE(valor_total_critica, 0)) AS valor_total_critica
            FROM pedidos_historico AS ph
            {"WHERE " + clausula if clausula else ""}
            GROUP BY cnpj_cliente, razao_social
            ORDER BY valor_total_pedido DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def relatorio_produtos(filtros: dict | None = None) -> list[dict]:
    """Agregado por produto (todas as linhas de histórico, Pedido e
    Crítica juntos) — quantidade e valor total, e quantas vezes esse
    produto foi parar na Crítica."""
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")
    condicoes = [clausula] if clausula else []
    if filtros and filtros.get("produto"):
        condicoes.append("(ih.codigo_produto LIKE ? OR ih.codigo_acrus LIKE ? OR ih.descricao LIKE ?)")
        termo = f"%{filtros['produto']}%"
        parametros.extend([termo, termo, termo])

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                ih.codigo_produto, ih.codigo_acrus, ih.descricao,
                SUM(COALESCE(ih.quantidade, 0)) AS quantidade_total,
                SUM(COALESCE(ih.valor_total, 0)) AS valor_total,
                SUM(CASE WHEN ih.origem = 'critica' THEN 1 ELSE 0 END) AS vezes_criticado,
                COUNT(*) AS total_linhas
            FROM itens_historico ih
            JOIN pedidos_historico ph ON ph.id = ih.pedido_historico_id
            {"WHERE " + " AND ".join(condicoes) if condicoes else ""}
            GROUP BY ih.codigo_produto, ih.codigo_acrus, ih.descricao
            ORDER BY valor_total DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def relatorio_motivos_critica(filtros: dict | None = None) -> list[dict]:
    """Agregado pelos motivos de crítica (texto combinado, ex.: "Sem
    estoque / Divergência de preço...") — quantos itens e quanto valor
    cada motivo representa. Simplificação deliberada: quando um item tem
    mais de um motivo ao mesmo tempo, conta como a combinação inteira,
    não como cada motivo separado."""
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")
    condicoes = ["ih.origem = 'critica'"]
    if clausula:
        condicoes.append(clausula)

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                ih.motivo_critica,
                COUNT(*) AS total_itens,
                SUM(COALESCE(ih.valor_total, 0)) AS valor_total_perdido
            FROM itens_historico ih
            JOIN pedidos_historico ph ON ph.id = ih.pedido_historico_id
            WHERE {" AND ".join(condicoes)}
            GROUP BY ih.motivo_critica
            ORDER BY valor_total_perdido DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def relatorio_produtos_criticados(filtros: dict | None = None) -> list[dict]:
    """Ranking de produtos por crítica especificamente (diferente de
    `relatorio_produtos`, que agrega Pedido+Crítica juntos e ordena pelo
    valor total movimentado) — quantas vezes cada produto foi parar na
    Crítica e quanto valor isso representou, ordenado pelo valor perdido.
    """
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")
    condicoes = ["ih.origem = 'critica'"]
    if clausula:
        condicoes.append(clausula)
    if filtros and filtros.get("produto"):
        condicoes.append("(ih.codigo_produto LIKE ? OR ih.codigo_acrus LIKE ? OR ih.descricao LIKE ?)")
        termo = f"%{filtros['produto']}%"
        parametros.extend([termo, termo, termo])

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                ih.codigo_produto, ih.codigo_acrus, ih.descricao,
                COUNT(*) AS vezes_criticado,
                SUM(COALESCE(ih.valor_total, 0)) AS valor_total_perdido
            FROM itens_historico ih
            JOIN pedidos_historico ph ON ph.id = ih.pedido_historico_id
            WHERE {" AND ".join(condicoes)}
            GROUP BY ih.codigo_produto, ih.codigo_acrus, ih.descricao
            ORDER BY valor_total_perdido DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def relatorio_clientes_taxa_critica(filtros: dict | None = None) -> list[dict]:
    """Por cliente: total de pedidos, quantos geraram Crítica, a taxa (%)
    e o valor perdido — ordenado pela taxa, pra destacar quem mais tem
    pedido cortado, não só quem mais compra (diferente de
    `relatorio_clientes`, ordenado por valor total pedido).
    """
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")
    condicoes = [clausula] if clausula else []
    if filtros and filtros.get("produto"):
        condicoes.append(
            "EXISTS ("
            "SELECT 1 FROM itens_historico ih WHERE ih.pedido_historico_id = ph.id "
            "AND (ih.codigo_produto LIKE ? OR ih.codigo_acrus LIKE ? OR ih.descricao LIKE ?)"
            ")"
        )
        termo = f"%{filtros['produto']}%"
        parametros.extend([termo, termo, termo])

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                cnpj_cliente, razao_social,
                COUNT(*) AS total_pedidos,
                SUM(gerou_critica) AS pedidos_com_critica,
                ROUND(100.0 * SUM(gerou_critica) / COUNT(*), 1) AS taxa_critica_pct,
                SUM(COALESCE(valor_total_critica, 0)) AS valor_total_critica
            FROM pedidos_historico AS ph
            {"WHERE " + " AND ".join(condicoes) if condicoes else ""}
            GROUP BY cnpj_cliente, razao_social
            ORDER BY taxa_critica_pct DESC, valor_total_critica DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def relatorio_vendedores_taxa_critica(filtros: dict | None = None) -> list[dict]:
    """Mesma ideia de `relatorio_clientes_taxa_critica`, agrupado por
    vendedor — pode apontar um problema sistemático (treinamento, rota)
    de um vendedor específico.
    """
    clausula, parametros = _filtro_pedidos_historico(filtros, alias="ph")
    condicoes = [clausula] if clausula else []
    if filtros and filtros.get("produto"):
        condicoes.append(
            "EXISTS ("
            "SELECT 1 FROM itens_historico ih WHERE ih.pedido_historico_id = ph.id "
            "AND (ih.codigo_produto LIKE ? OR ih.codigo_acrus LIKE ? OR ih.descricao LIKE ?)"
            ")"
        )
        termo = f"%{filtros['produto']}%"
        parametros.extend([termo, termo, termo])

    with closing(_conectar()) as conn:
        conn.row_factory = sqlite3.Row
        linhas = conn.execute(
            f"""
            SELECT
                vendedor,
                COUNT(*) AS total_pedidos,
                SUM(gerou_critica) AS pedidos_com_critica,
                ROUND(100.0 * SUM(gerou_critica) / COUNT(*), 1) AS taxa_critica_pct,
                SUM(COALESCE(valor_total_critica, 0)) AS valor_total_critica
            FROM pedidos_historico AS ph
            {"WHERE " + " AND ".join(condicoes) if condicoes else ""}
            GROUP BY vendedor
            ORDER BY taxa_critica_pct DESC, valor_total_critica DESC
            """,
            parametros,
        ).fetchall()

    return [dict(linha) for linha in linhas]


def fazer_backup_diario() -> Path | None:
    """Faz uma cópia de segurança do produtos.db, no máximo uma por dia.

    Hoje esse arquivo guarda, além do cadastro (produtos/clientes/
    vendedores), todo o histórico de pedidos processados
    (pedidos_historico/itens_historico) que alimenta os relatórios — e
    não existe em nenhum outro lugar pra ser reconstruído se o arquivo se
    perder. Chamada no início da aplicação (web_app.py), antes de
    qualquer sincronização do Salesforce poder sobrescrever o cadastro.

    Usa a API de backup nativa do SQLite (`Connection.backup`), não um
    simples copy de arquivo — ela produz uma cópia consistente mesmo com
    o banco em uso, em vez de arriscar copiar um arquivo no meio de uma
    escrita.
    """
    if not DB_PATH.exists():
        return None

    PASTA_BACKUPS_DB.mkdir(parents=True, exist_ok=True)
    nome_hoje = f"produtos_{datetime.now(FUSO_HORARIO_LOCAL):%Y%m%d}.db"
    destino = PASTA_BACKUPS_DB / nome_hoje
    if destino.exists():
        return destino

    with closing(_conectar()) as origem, closing(sqlite3.connect(destino)) as copia:
        origem.backup(copia)

    _remover_backups_db_antigos()
    return destino


def _remover_backups_db_antigos() -> None:
    backups = sorted(PASTA_BACKUPS_DB.glob("produtos_*.db"))
    excedentes = backups[:-RETENCAO_BACKUPS_DB] if len(backups) > RETENCAO_BACKUPS_DB else []
    for arquivo in excedentes:
        arquivo.unlink(missing_ok=True)


inicializar_db()
