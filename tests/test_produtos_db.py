import re
import sqlite3
import zipfile
from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook

import produtos_db

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"


def _construir_produtos_xlsx(criado_em=None, ref="0502-ME0999", estoque=5, sem_metadado_created=False):
    """Monta um xlsx de produtos em memória, com `created` controlado pelo teste."""
    wb = Workbook()
    ws = wb.active
    ws.append([
        "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
        "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
        "Ativo", "Local/Depósito",
    ])
    ws.append(["9999999999999", ref, "PRODUTO TESTE", "FAB", "TABELA A", "CX", 1, 1.0, estoque, True, "DEP"])

    if criado_em is not None:
        wb.properties.created = criado_em

    buffer = BytesIO()
    wb.save(buffer)
    conteudo = buffer.getvalue()

    if sem_metadado_created:
        conteudo = _remover_metadado_created(conteudo)

    return conteudo


def _remover_metadado_created(conteudo_xlsx: bytes) -> bytes:
    """Remove <dcterms:created> do core.xml, simulando um export sem esse metadado."""
    with zipfile.ZipFile(BytesIO(conteudo_xlsx)) as zin:
        arquivos = {nome: zin.read(nome) for nome in zin.namelist()}

    core = arquivos["docProps/core.xml"].decode("utf-8")
    arquivos["docProps/core.xml"] = re.sub(
        r"<dcterms:created[^>]*>.*?</dcterms:created>", "", core
    ).encode("utf-8")

    saida = BytesIO()
    with zipfile.ZipFile(saida, "w", zipfile.ZIP_DEFLATED) as zout:
        for nome, dados in arquivos.items():
            zout.writestr(nome, dados)

    return saida.getvalue()


# ------------------------------------------------------------
# importar_produtos
# ------------------------------------------------------------
def test_importar_produtos_conta_linhas(db_temporario):
    xlsx = (FIXTURES_DIR / "produtos_amostra.xlsx").read_bytes()
    total = produtos_db.importar_produtos(xlsx)
    assert total == 5


def test_importar_produtos_grava_atualizado_em_no_fuso_local(db_temporario):
    # atualizado_em precisa ficar em horário de Brasília (UTC-3), não UTC,
    # para bater com o que o usuário vê ao inspecionar o banco diretamente.
    xlsx = (FIXTURES_DIR / "produtos_amostra.xlsx").read_bytes()
    produtos_db.importar_produtos(xlsx)

    with produtos_db._conectar() as conn:
        atualizado_em = conn.execute("SELECT atualizado_em FROM produtos LIMIT 1").fetchone()[0]

    assert atualizado_em.endswith("-03:00")
    valor = datetime.fromisoformat(atualizado_em)
    assert valor.utcoffset() == timedelta(hours=-3)


def test_importar_produtos_upsert_atualiza_valores(db_temporario):
    # Duas planilhas com o mesmo Ref/Tabela mas `created` diferentes (mais nova
    # de propósito): reimportar o mesmo Ref deve atualizar o valor, não duplicar.
    v1 = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 1, 10, 0, 0), ref="0502-ME0001", estoque=50)
    v2 = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 2, 10, 0, 0), ref="0502-ME0001", estoque=100)

    produtos_db.importar_produtos(v1)
    produtos_db.importar_produtos(v2)

    resultado = produtos_db.resolver_itens(
        [{"produto": "0502-ME0001", "ean": ""}], cnpj_cliente=""
    )
    assert resultado[0]["encontrado"] is True
    assert resultado[0]["estoque"] == 100


# ------------------------------------------------------------
# importar_clientes
# ------------------------------------------------------------
def test_importar_clientes_conta_linhas(db_temporario):
    xlsx = (FIXTURES_DIR / "clientes_amostra.xlsx").read_bytes()
    total = produtos_db.importar_clientes(xlsx)
    assert total == 2


# ------------------------------------------------------------
# importar_clientes_normalizados (sincronização Salesforce)
# ------------------------------------------------------------
def test_importar_clientes_normalizados_grava_e_normaliza_cnpj(db_temporario):
    linhas = [{"cnpj": "31.838.128/0022-87", "tabela_preco": "TABELA GERAL (01)"}]

    total, _ = produtos_db.importar_clientes_normalizados(linhas)

    assert total == 1
    with produtos_db._conectar() as conn:
        linha = conn.execute(
            "SELECT tabela_preco FROM clientes_tabela_preco WHERE cnpj = ?", ("31838128002287",)
        ).fetchone()
    assert linha is not None
    assert linha[0] == "TABELA GERAL (01)"


def test_importar_clientes_normalizados_ignora_linha_sem_tabela(db_temporario):
    linhas = [{"cnpj": "31838128002287", "tabela_preco": ""}]

    total, _ = produtos_db.importar_clientes_normalizados(linhas)

    assert total == 0


def test_importar_clientes_normalizados_faz_upsert_nao_duplica(db_temporario):
    produtos_db.importar_clientes_normalizados([{"cnpj": "31838128002287", "tabela_preco": "TABELA GERAL (01)"}])
    produtos_db.importar_clientes_normalizados([{"cnpj": "31838128002287", "tabela_preco": "TABELA VANGUARDA (10)"}])

    with produtos_db._conectar() as conn:
        total_linhas = conn.execute(
            "SELECT COUNT(*) FROM clientes_tabela_preco WHERE cnpj = ?", ("31838128002287",)
        ).fetchone()[0]
        tabela_atual = conn.execute(
            "SELECT tabela_preco FROM clientes_tabela_preco WHERE cnpj = ?", ("31838128002287",)
        ).fetchone()[0]

    assert total_linhas == 1
    assert tabela_atual == "TABELA VANGUARDA (10)"


def test_importar_clientes_normalizados_preserva_clientes_de_planilha(db_temporario):
    xlsx = (FIXTURES_DIR / "clientes_amostra.xlsx").read_bytes()
    produtos_db.importar_clientes(xlsx)

    total, _ = produtos_db.importar_clientes_normalizados(
        [{"cnpj": "31838128002287", "tabela_preco": "TABELA GERAL (01)"}]
    )  # não deve levantar nem apagar o resto

    assert total == 1
    with produtos_db._conectar() as conn:
        (total_geral,) = conn.execute("SELECT COUNT(*) FROM clientes_tabela_preco").fetchone()
    assert total_geral >= 2


# ------------------------------------------------------------
# cadastro_disponivel
# ------------------------------------------------------------
def test_cadastro_disponivel_falso_quando_vazio(db_temporario):
    assert produtos_db.cadastro_disponivel() is False


def test_cadastro_disponivel_true_apos_importar(db_com_dados):
    assert produtos_db.cadastro_disponivel() is True


# ------------------------------------------------------------
# resolver_itens
# ------------------------------------------------------------
def test_resolver_item_ativo_por_ref_e_tabela_do_cliente(db_com_dados):
    itens = [{"produto": "0502-ME0001", "ean": ""}]
    resultado = produtos_db.resolver_itens(itens, cnpj_cliente="11.222.333/0001-81")
    assert resultado[0] == {"encontrado": True, "ativo": True, "estoque": 100}


def test_resolver_itens_com_detalhes_traz_ean_do_cadastro(db_com_dados):
    # O EAN retornado é o do cadastro (produtos.ean), independente do que
    # o item do e-mail já trouxer em item["ean"] (aqui, um EAN diferente,
    # de propósito, pra deixar claro que a fonte é o banco, não o e-mail).
    itens = [{"produto": "0502-ME0001", "ean": "9999999999999"}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")
    assert resultado[0]["encontrado"] is True
    assert resultado[0]["ean"] == "1111111111111"


def test_resolver_itens_com_detalhes_ean_none_quando_nao_encontrado(db_com_dados):
    itens = [{"produto": "0502-INEXISTENTE", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")
    assert resultado[0]["encontrado"] is False
    assert resultado[0]["ean"] is None


def test_resolver_itens_com_detalhes_traz_id_externo_resolvido(db_com_dados):
    itens = [{"produto": "0502-ME0001", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")
    assert resultado[0]["id_externo"] == "0502-ME0001"


def test_resolver_itens_com_detalhes_id_externo_none_quando_nao_encontrado(db_com_dados):
    itens = [{"produto": "0502-INEXISTENTE", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")
    assert resultado[0]["id_externo"] is None


def test_resolver_item_inativo(db_com_dados):
    itens = [{"produto": "0502-ME0002", "ean": ""}]
    resultado = produtos_db.resolver_itens(itens, cnpj_cliente="11222333000181")
    assert resultado[0]["encontrado"] is True
    assert resultado[0]["ativo"] is False


def test_resolver_item_nao_encontrado(db_com_dados):
    itens = [{"produto": "0502-INEXISTENTE", "ean": ""}]
    resultado = produtos_db.resolver_itens(itens, cnpj_cliente="11222333000181")
    assert resultado[0] == {"encontrado": False, "ativo": None, "estoque": None}


def test_resolver_item_nao_cai_mais_para_ean_quando_ref_nao_bate(db_com_dados):
    # Decisão de negócio: o EAN que vem no e-mail do pedido não é confiável
    # e nunca deve ser usado para localizar o produto — só a Ref. Uma Ref
    # que não bate com nada no cadastro é "não encontrado", mesmo que o
    # item traga um EAN que exista no cadastro.
    itens = [{"produto": "0502-REF-QUE-NAO-EXISTE", "ean": "4444444444444"}]
    resultado = produtos_db.resolver_itens(itens, cnpj_cliente="")
    assert resultado[0]["encontrado"] is False


def test_resolver_item_sem_cnpj_conhecido_cai_para_ref_em_qualquer_tabela(db_com_dados):
    itens = [{"produto": "0502-ME0003", "ean": ""}]
    resultado = produtos_db.resolver_itens(itens, cnpj_cliente="00000000000000")
    assert resultado[0]["encontrado"] is True
    assert resultado[0]["estoque"] == 1


def test_resolver_item_fallback_e_deterministico_com_produto_em_varias_tabelas(db_temporario):
    # Mesmo id_externo em duas tabelas de preço, sem CNPJ conhecido pra
    # desambiguar — precisa sempre escolher a mesma linha (aqui, a tabela
    # ordenada primeiro alfabeticamente), nunca uma arbitrária dependente
    # da ordem interna do SQLite.
    produtos_db.importar_produtos_normalizados(
        [
            {"id_externo": "0502-MEDET1", "tabela_preco": "TABELA B", "qtd_estoque": 999, "ativo": True},
            {"id_externo": "0502-MEDET1", "tabela_preco": "TABELA A", "qtd_estoque": 1, "ativo": True},
        ]
    )

    itens = [{"produto": "0502-MEDET1", "ean": ""}]
    for _ in range(3):
        resultado = produtos_db.resolver_itens(itens, cnpj_cliente="")
        assert resultado[0]["estoque"] == 1


# ------------------------------------------------------------
# importar_embalagens_produtos / listar_embalagens
# ------------------------------------------------------------
def test_importar_embalagens_produtos_conta_linhas_validas(db_temporario):
    linhas = [
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "ct", "fator_conversao": 6},
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "cx", "fator_conversao": 72},
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "un", "fator_conversao": 1},
    ]

    total = produtos_db.importar_embalagens_produtos(linhas)

    assert total == 3


def test_importar_embalagens_produtos_normaliza_tipo_para_maiusculo(db_temporario):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0761214", "tipo_embalagem": "cx", "fator_conversao": 72}]
    )

    embalagens = produtos_db.listar_embalagens("0502-ME0761214")

    assert embalagens == [{"tipo_embalagem": "CX", "fator_conversao": 72.0}]


def test_importar_embalagens_produtos_ignora_linha_sem_fator(db_temporario):
    linhas = [
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "CX", "fator_conversao": None},
        {"id_externo": "0502-ME0761214", "tipo_embalagem": "", "fator_conversao": 72},
        {"id_externo": "", "tipo_embalagem": "CX", "fator_conversao": 72},
    ]

    total = produtos_db.importar_embalagens_produtos(linhas)

    assert total == 0


def test_importar_embalagens_produtos_faz_upsert_nao_duplica(db_temporario):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0761214", "tipo_embalagem": "CX", "fator_conversao": 72}]
    )
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0761214", "tipo_embalagem": "CX", "fator_conversao": 100}]
    )

    embalagens = produtos_db.listar_embalagens("0502-ME0761214")

    assert embalagens == [{"tipo_embalagem": "CX", "fator_conversao": 100.0}]


def test_listar_embalagens_ordenadas_pelo_menor_fator(db_temporario):
    produtos_db.importar_embalagens_produtos(
        [
            {"id_externo": "0502-ME0761214", "tipo_embalagem": "CX", "fator_conversao": 72},
            {"id_externo": "0502-ME0761214", "tipo_embalagem": "CT", "fator_conversao": 6},
            {"id_externo": "0502-ME0761214", "tipo_embalagem": "UN", "fator_conversao": 1},
        ]
    )

    embalagens = produtos_db.listar_embalagens("0502-ME0761214")

    assert [e["tipo_embalagem"] for e in embalagens] == ["UN", "CT", "CX"]


def test_listar_embalagens_vazio_quando_produto_sem_embalagens(db_temporario):
    assert produtos_db.listar_embalagens("0502-SEM-EMBALAGEM") == []


# ------------------------------------------------------------
# salvar_correcao_embalagem / remover_correcao_embalagem / listar_embalagens_detalhadas
# ------------------------------------------------------------
def test_salvar_correcao_embalagem_tem_prioridade_sobre_sincronizado(db_temporario):
    # Anomalia real: Salesforce sincronizou DZ com fator 1 (devia ser 12).
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0766895", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    produtos_db.salvar_correcao_embalagem("0502-ME0766895", "dz", 12)

    assert produtos_db.listar_embalagens("0502-ME0766895") == [
        {"tipo_embalagem": "DZ", "fator_conversao": 12.0}
    ]


def test_salvar_correcao_embalagem_sobrevive_a_nova_sincronizacao(db_temporario):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0766895", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    produtos_db.salvar_correcao_embalagem("0502-ME0766895", "DZ", 12)

    # Simula uma nova sincronização trazendo de volta o mesmo dado errado.
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0766895", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )

    assert produtos_db.listar_embalagens("0502-ME0766895") == [
        {"tipo_embalagem": "DZ", "fator_conversao": 12.0}
    ]


def test_salvar_correcao_embalagem_para_tipo_sem_contrapartida_sincronizada(db_temporario):
    # Também serve para cadastrar manualmente um tipo que o Salesforce nunca trouxe.
    produtos_db.salvar_correcao_embalagem("0502-ME0999", "PCT", 5)

    assert produtos_db.listar_embalagens("0502-ME0999") == [
        {"tipo_embalagem": "PCT", "fator_conversao": 5.0}
    ]


def test_salvar_correcao_embalagem_normaliza_tipo_para_maiusculo(db_temporario):
    produtos_db.salvar_correcao_embalagem("0502-ME0999", "dz", 12)

    detalhes = produtos_db.listar_embalagens_detalhadas("0502-ME0999")
    assert detalhes[0]["tipo_embalagem"] == "DZ"


def test_salvar_correcao_embalagem_rejeita_sem_id_externo(db_temporario):
    with pytest.raises(ValueError):
        produtos_db.salvar_correcao_embalagem("", "DZ", 12)


def test_salvar_correcao_embalagem_rejeita_sem_tipo(db_temporario):
    with pytest.raises(ValueError):
        produtos_db.salvar_correcao_embalagem("0502-ME0999", "", 12)


def test_salvar_correcao_embalagem_rejeita_fator_invalido(db_temporario):
    with pytest.raises(ValueError):
        produtos_db.salvar_correcao_embalagem("0502-ME0999", "DZ", "abc")


def test_salvar_correcao_embalagem_rejeita_fator_zero_ou_negativo(db_temporario):
    with pytest.raises(ValueError):
        produtos_db.salvar_correcao_embalagem("0502-ME0999", "DZ", 0)
    with pytest.raises(ValueError):
        produtos_db.salvar_correcao_embalagem("0502-ME0999", "DZ", -1)


def test_remover_correcao_embalagem_reverte_para_sincronizado(db_temporario):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0766895", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    produtos_db.salvar_correcao_embalagem("0502-ME0766895", "DZ", 12)
    produtos_db.remover_correcao_embalagem("0502-ME0766895", "DZ")

    assert produtos_db.listar_embalagens("0502-ME0766895") == [
        {"tipo_embalagem": "DZ", "fator_conversao": 1.0}
    ]


def test_remover_correcao_embalagem_sem_contrapartida_sincronizada_some(db_temporario):
    produtos_db.salvar_correcao_embalagem("0502-ME0999", "PCT", 5)
    produtos_db.remover_correcao_embalagem("0502-ME0999", "PCT")

    assert produtos_db.listar_embalagens("0502-ME0999") == []


# ------------------------------------------------------------
# de/para código do cliente <-> produto (ver resolver_itens_com_detalhes)
# ------------------------------------------------------------
def test_salvar_de_para_cliente_rejeita_sem_cnpj(db_temporario):
    with pytest.raises(ValueError, match="CNPJ"):
        produtos_db.salvar_de_para_cliente("", "45522", "0502-ME0009999")


def test_salvar_de_para_cliente_rejeita_sem_codigo_cliente(db_temporario):
    with pytest.raises(ValueError, match="código do produto"):
        produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "", "0502-ME0009999")


def test_salvar_de_para_cliente_rejeita_sem_id_externo(db_temporario):
    with pytest.raises(ValueError, match="nosso cadastro"):
        produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "")


def test_buscar_de_para_cliente_none_quando_nao_cadastrado(db_temporario):
    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") is None


def test_salvar_e_buscar_de_para_cliente(db_temporario):
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0009999")

    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") == "0502-ME0009999"
    # CNPJ só com dígitos tem que achar o mesmo de/para salvo com pontuação.
    assert produtos_db.buscar_de_para_cliente("11222333000181", "45522") == "0502-ME0009999"


def test_salvar_de_para_cliente_mesma_chave_atualiza_em_vez_de_duplicar(db_temporario):
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0001")
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0002")

    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") == "0502-ME0002"
    assert len(produtos_db.listar_de_para_cliente()) == 1


def test_salvar_de_para_cliente_mesmo_codigo_clientes_diferentes_nao_colide(db_temporario):
    # Cada cliente numera do seu jeito — o mesmo código "45522" pode
    # significar produtos diferentes pra clientes diferentes.
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0001")
    produtos_db.salvar_de_para_cliente("22.333.444/0001-92", "45522", "0502-ME0002")

    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") == "0502-ME0001"
    assert produtos_db.buscar_de_para_cliente("22.333.444/0001-92", "45522") == "0502-ME0002"


def test_remover_de_para_cliente(db_temporario):
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0009999")
    produtos_db.remover_de_para_cliente("11.222.333/0001-81", "45522")

    assert produtos_db.buscar_de_para_cliente("11.222.333/0001-81", "45522") is None


def test_listar_de_para_cliente_traz_cadastrados(db_com_dados):
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0001")

    linhas = produtos_db.listar_de_para_cliente()

    assert len(linhas) == 1
    assert linhas[0]["cnpj_cliente"] == "11222333000181"
    assert linhas[0]["codigo_cliente"] == "45522"
    assert linhas[0]["id_externo"] == "0502-ME0001"
    assert linhas[0]["nome_produto"]  # confere que o JOIN com produtos achou o nome


def test_resolver_itens_com_detalhes_de_para_cliente_tem_prioridade(db_com_dados):
    # Mesmo o item trazendo uma referência extraída que resolveria pra um
    # produto diferente (ME0002, inativo), o de/para cadastrado pro
    # código do cliente "45522" tem que vencer e resolver pro ME0001.
    produtos_db.salvar_de_para_cliente("11.222.333/0001-81", "45522", "0502-ME0001")

    itens = [{"produto": "0502-ME0002", "codigo_acrus": "45522", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")

    assert resultado[0]["encontrado"] is True
    assert resultado[0]["id_externo"] == "0502-ME0001"
    assert resultado[0]["ativo"] is True


def test_resolver_itens_com_detalhes_sem_de_para_usa_referencia_normal(db_com_dados):
    # Sem de/para cadastrado pra esse código, comportamento de sempre.
    itens = [{"produto": "0502-ME0002", "codigo_acrus": "45522", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")

    assert resultado[0]["id_externo"] == "0502-ME0002"
    assert resultado[0]["ativo"] is False


def test_resolver_itens_com_detalhes_de_para_cliente_diferente_nao_se_aplica(db_com_dados):
    # De/para cadastrado pra OUTRO cliente não pode vazar pra esse item.
    produtos_db.salvar_de_para_cliente("22.333.444/0001-92", "45522", "0502-ME0001")

    itens = [{"produto": "0502-ME0002", "codigo_acrus": "45522", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")

    assert resultado[0]["id_externo"] == "0502-ME0002"


def test_listar_embalagens_detalhadas_mostra_sincronizado_e_corrigido(db_temporario):
    produtos_db.importar_embalagens_produtos(
        [
            {"id_externo": "0502-ME0766895", "tipo_embalagem": "DZ", "fator_conversao": 1},
            {"id_externo": "0502-ME0766895", "tipo_embalagem": "CX", "fator_conversao": 6},
        ]
    )
    produtos_db.salvar_correcao_embalagem("0502-ME0766895", "DZ", 12)

    detalhes = produtos_db.listar_embalagens_detalhadas("0502-ME0766895")

    assert {d["tipo_embalagem"]: d for d in detalhes} == {
        "CX": {"tipo_embalagem": "CX", "fator_sincronizado": 6.0, "fator_corrigido": None, "fator_efetivo": 6.0},
        "DZ": {"tipo_embalagem": "DZ", "fator_sincronizado": 1.0, "fator_corrigido": 12.0, "fator_efetivo": 12.0},
    }


def test_buscar_produto_embalagens_traz_nome_quando_encontrado(db_com_dados):
    produtos_db.salvar_correcao_embalagem("0502-ME0001", "DZ", 12)

    resultado = produtos_db.buscar_produto_embalagens("0502-ME0001")

    assert resultado["encontrado"] is True
    assert resultado["nome_produto"]
    assert resultado["embalagens"] == [
        {"tipo_embalagem": "DZ", "fator_sincronizado": None, "fator_corrigido": 12.0, "fator_efetivo": 12.0}
    ]


def test_buscar_produto_embalagens_nao_encontrado_ainda_lista_embalagens(db_temporario):
    produtos_db.salvar_correcao_embalagem("0502-INEXISTENTE", "DZ", 12)

    resultado = produtos_db.buscar_produto_embalagens("0502-INEXISTENTE")

    assert resultado["encontrado"] is False
    assert resultado["nome_produto"] is None
    assert resultado["embalagens"] == [
        {"tipo_embalagem": "DZ", "fator_sincronizado": None, "fator_corrigido": 12.0, "fator_efetivo": 12.0}
    ]


def test_buscar_produto_embalagens_por_ean(db_com_dados):
    # Produto 0502-ME0001 tem EAN "1111111111111" (produtos_amostra.xlsx —
    # ver test_resolver_itens_com_detalhes_traz_ean_do_cadastro). Buscar
    # pelo EAN deve achar o mesmo produto que buscar pela Ref.
    produtos_db.salvar_correcao_embalagem("0502-ME0001", "DZ", 12)

    resultado = produtos_db.buscar_produto_embalagens("1111111111111")

    assert resultado["encontrado"] is True
    assert resultado["id_externo"] == "0502-ME0001"
    assert resultado["embalagens"] == [
        {"tipo_embalagem": "DZ", "fator_sincronizado": None, "fator_corrigido": 12.0, "fator_efetivo": 12.0}
    ]


def test_buscar_produto_embalagens_por_ref_sem_prefixo_de_filial(db_com_dados):
    # Digitar só "ME0001" (sem o prefixo de filial "0502-") também precisa
    # achar o produto — conveniência pra quem só tem a Ref "curta" em mãos.
    produtos_db.salvar_correcao_embalagem("0502-ME0001", "DZ", 12)

    resultado = produtos_db.buscar_produto_embalagens("ME0001")

    assert resultado["encontrado"] is True
    assert resultado["id_externo"] == "0502-ME0001"
    assert resultado["embalagens"] == [
        {"tipo_embalagem": "DZ", "fator_sincronizado": None, "fator_corrigido": 12.0, "fator_efetivo": 12.0}
    ]


def test_buscar_produto_embalagens_ref_tem_prioridade_sobre_ean(db_temporario):
    produtos_db.importar_produtos_normalizados(
        [
            {
                "id_externo": "0502-ME0777",
                "tabela_preco": "TABELA A",
                "ean": "9999999999999",
                "nome_produto": "PRODUTO A",
                "preco_unitario": 1.0,
                "qtd_estoque": 10,
                "ativo": True,
            }
        ]
    )

    resultado = produtos_db.buscar_produto_embalagens("0502-ME0777")

    assert resultado["encontrado"] is True
    assert resultado["id_externo"] == "0502-ME0777"
    assert resultado["nome_produto"] == "PRODUTO A"


def test_buscar_produto_embalagens_ean_inexistente_cai_para_busca_crua(db_temporario):
    resultado = produtos_db.buscar_produto_embalagens("0000000000000")

    assert resultado["encontrado"] is False
    assert resultado["id_externo"] == "0000000000000"


def test_resolver_itens_com_detalhes_usa_correcao_manual_de_embalagem(db_com_dados):
    produtos_db.importar_embalagens_produtos(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 1}]
    )
    produtos_db.salvar_correcao_embalagem("0502-ME0001", "DZ", 12)

    itens = [{"produto": "0502-ME0001", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")

    assert resultado[0]["embalagens"] == [{"tipo_embalagem": "DZ", "fator_conversao": 12.0}]


def test_resolver_itens_com_detalhes_traz_embalagens_do_produto(db_com_dados):
    produtos_db.importar_embalagens_produtos(
        [
            {"id_externo": "0502-ME0001", "tipo_embalagem": "CX", "fator_conversao": 72},
            {"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12},
        ]
    )

    itens = [{"produto": "0502-ME0001", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")

    assert resultado[0]["embalagens"] == [
        {"tipo_embalagem": "DZ", "fator_conversao": 12.0},
        {"tipo_embalagem": "CX", "fator_conversao": 72.0},
    ]


def test_resolver_itens_com_detalhes_embalagens_vazia_quando_produto_nao_tem(db_com_dados):
    itens = [{"produto": "0502-ME0001", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")

    assert resultado[0]["embalagens"] == []


def test_resolver_itens_com_detalhes_embalagens_vazia_quando_nao_encontrado(db_com_dados):
    itens = [{"produto": "0502-INEXISTENTE", "ean": ""}]
    resultado = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente="11.222.333/0001-81")

    assert resultado[0]["embalagens"] == []


# ------------------------------------------------------------
# validade do cadastro de produtos (cadastro_produtos_desatualizado / info_cadastro_produtos)
# ------------------------------------------------------------
def test_ultima_importacao_produtos_none_quando_nunca_importado(db_temporario):
    assert produtos_db.ultima_importacao_produtos() is None


def test_cadastro_produtos_desatualizado_true_quando_nunca_importado(db_temporario):
    assert produtos_db.cadastro_produtos_desatualizado() is True


def test_cadastro_produtos_desatualizado_false_logo_apos_importar(db_com_dados):
    assert produtos_db.cadastro_produtos_desatualizado() is False


def test_cadastro_produtos_desatualizado_true_com_limite_negativo(db_com_dados):
    # Qualquer tempo decorrido, mesmo ínfimo, já ultrapassa um limite negativo.
    assert produtos_db.cadastro_produtos_desatualizado(limite_horas=-1) is True


def test_cadastro_produtos_desatualizado_true_quando_importacao_antiga(db_com_dados):
    antiga = (datetime.now(timezone.utc) - timedelta(hours=5)).isoformat()
    with produtos_db._conectar() as conn:
        conn.execute(
            "UPDATE metadados_importacao SET atualizado_em = ? WHERE tipo = 'produtos'",
            (antiga,),
        )
        conn.commit()

    assert produtos_db.cadastro_produtos_desatualizado() is True


def test_info_cadastro_produtos_nunca_importado(db_temporario):
    info = produtos_db.info_cadastro_produtos()
    assert info == {"ultima_importacao": None, "horas_desde": None, "desatualizado": True}


def test_info_cadastro_produtos_recem_importado(db_com_dados):
    info = produtos_db.info_cadastro_produtos()
    assert info["desatualizado"] is False
    assert info["ultima_importacao"] is not None
    assert 0 <= info["horas_desde"] < 0.01


# ------------------------------------------------------------
# importar_produtos: recusa de planilha duplicada/mais antiga (metadado "created")
# ------------------------------------------------------------
def test_importar_produtos_recusa_mesma_planilha(db_temporario):
    criado_em = datetime(2026, 1, 1, 10, 0, 0)
    xlsx = _construir_produtos_xlsx(criado_em=criado_em)

    produtos_db.importar_produtos(xlsx)

    with pytest.raises(produtos_db.ImportacaoDuplicadaError, match="já foi importada"):
        produtos_db.importar_produtos(xlsx)


def test_importar_produtos_recusa_planilha_mais_antiga(db_temporario):
    mais_nova = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 5, 10, 0, 0))
    mais_antiga = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 1, 10, 0, 0))

    produtos_db.importar_produtos(mais_nova)

    with pytest.raises(produtos_db.ImportacaoDuplicadaError, match="mais antiga"):
        produtos_db.importar_produtos(mais_antiga)


def test_importar_produtos_aceita_planilha_mais_nova(db_temporario):
    v1 = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 1, 10, 0, 0), ref="0502-ME0001")
    v2 = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 2, 10, 0, 0), ref="0502-ME0002")

    produtos_db.importar_produtos(v1)
    total = produtos_db.importar_produtos(v2)  # não deve levantar

    assert total == 1
    # o produto da v2 deve estar no cadastro
    resultado = produtos_db.resolver_itens([{"produto": "0502-ME0002", "ean": ""}], cnpj_cliente="")
    assert resultado[0]["encontrado"] is True


def test_importar_produtos_sem_metadado_created_nao_bloqueia(db_temporario):
    com_data = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 1, 10, 0, 0))
    sem_metadado = _construir_produtos_xlsx(sem_metadado_created=True, ref="0502-ME0002")

    produtos_db.importar_produtos(com_data)
    total = produtos_db.importar_produtos(sem_metadado)  # não deve levantar

    assert total == 1


# ------------------------------------------------------------
# importar_produtos_normalizados (sincronização Salesforce)
# ------------------------------------------------------------
def test_importar_produtos_normalizados_conta_linhas_validas(db_temporario):
    linhas = [
        {
            "id_externo": "0502-ME0001",
            "tabela_preco": "TABELA GERAL (01)",
            "ean": "111",
            "nome_produto": "Produto 1",
            "conta_fabricante": "Fabricante A",
            "embalagem": "CX",
            "qtd_embalagem": 12,
            "preco_unitario": 5.99,
            "qtd_estoque": 10,
            "ativo": True,
            "local_deposito": "DEP CENTRAL",
        },
        {
            "id_externo": "0502-ME0002",
            "tabela_preco": "TABELA VANGUARDA (10)",
            "ean": "222",
            "nome_produto": "Produto 2",
            "conta_fabricante": None,
            "embalagem": None,
            "qtd_embalagem": None,
            "preco_unitario": 10.0,
            "qtd_estoque": None,
            "ativo": False,
            "local_deposito": None,
        },
    ]

    total, _ = produtos_db.importar_produtos_normalizados(linhas)

    assert total == 2
    resultado = produtos_db.resolver_itens([{"produto": "0502-ME0001", "ean": ""}], cnpj_cliente="")
    assert resultado[0] == {"encontrado": True, "ativo": True, "estoque": 10}


def test_importar_produtos_normalizados_ignora_linha_sem_chave(db_temporario):
    linhas = [{"id_externo": "", "tabela_preco": "TABELA GERAL (01)"}]

    total, _ = produtos_db.importar_produtos_normalizados(linhas)

    assert total == 0


def test_importar_produtos_normalizados_zero_linhas_nao_marca_cadastro_como_atualizado(db_temporario):
    # Uma sincronização que não grava nada (SOQL customizada quebrada,
    # resultado vazio) não pode mascarar o cadastro como "recém-atualizado"
    # — ver produtos_db.importar_produtos_normalizados.
    assert produtos_db.ultima_importacao_produtos() is None

    total, _ = produtos_db.importar_produtos_normalizados([{"id_externo": "", "tabela_preco": ""}])

    assert total == 0
    assert produtos_db.ultima_importacao_produtos() is None


def test_importar_produtos_zero_linhas_nao_marca_cadastro_como_atualizado(db_temporario):
    # Ref vazia na única linha de dados simula uma planilha sem nenhuma
    # linha válida (ex.: coluna obrigatória vazia em toda a planilha).
    xlsx = _construir_produtos_xlsx(ref="")

    total = produtos_db.importar_produtos(xlsx)

    assert total == 0
    assert produtos_db.ultima_importacao_produtos() is None


def test_importar_produtos_normalizados_faz_upsert_nao_duplica(db_temporario):
    linha_v1 = {
        "id_externo": "0502-ME0001",
        "tabela_preco": "TABELA GERAL (01)",
        "ean": "111",
        "nome_produto": "Produto 1",
        "conta_fabricante": None,
        "embalagem": None,
        "qtd_embalagem": None,
        "preco_unitario": 5.99,
        "qtd_estoque": 50,
        "ativo": True,
        "local_deposito": None,
    }
    linha_v2 = {**linha_v1, "qtd_estoque": 100}

    produtos_db.importar_produtos_normalizados([linha_v1])
    produtos_db.importar_produtos_normalizados([linha_v2])

    resultado = produtos_db.resolver_itens([{"produto": "0502-ME0001", "ean": ""}], cnpj_cliente="")
    assert resultado[0]["estoque"] == 100


def test_importar_produtos_normalizados_atualiza_validade_do_cadastro(db_temporario):
    assert produtos_db.cadastro_produtos_desatualizado() is True

    produtos_db.importar_produtos_normalizados(
        [
            {
                "id_externo": "0502-ME0001",
                "tabela_preco": "TABELA GERAL (01)",
                "ean": None,
                "nome_produto": "Produto 1",
                "conta_fabricante": None,
                "embalagem": None,
                "qtd_embalagem": None,
                "preco_unitario": 1.0,
                "qtd_estoque": 1,
                "ativo": True,
                "local_deposito": None,
            }
        ]
    )

    assert produtos_db.cadastro_produtos_desatualizado() is False


def test_importar_produtos_normalizados_nao_bloqueia_apos_importar_produtos_por_planilha(db_temporario):
    # Sincronizar via Salesforce depois de já ter importado por planilha não
    # deve levantar ImportacaoDuplicadaError — essa checagem só existe no
    # fluxo de xlsx (origem_criado_em), não no de sincronização ao vivo.
    xlsx = _construir_produtos_xlsx(criado_em=datetime(2026, 1, 1, 10, 0, 0), ref="0502-ME0001")
    produtos_db.importar_produtos(xlsx)

    total, _ = produtos_db.importar_produtos_normalizados(
        [
            {
                "id_externo": "0502-ME0002",
                "tabela_preco": "TABELA GERAL (01)",
                "ean": None,
                "nome_produto": "Produto 2",
                "conta_fabricante": None,
                "embalagem": None,
                "qtd_embalagem": None,
                "preco_unitario": 1.0,
                "qtd_estoque": 1,
                "ativo": True,
                "local_deposito": None,
            }
        ]
    )  # não deve levantar

    assert total == 1


# ------------------------------------------------------------
# reconciliação de registros removidos (importar_*_normalizados,
# reconciliar=True) — ver _reconciliar_por_chave/_aplicar_guarda_reconciliacao
# ------------------------------------------------------------
def test_importar_produtos_normalizados_reconciliar_remove_que_sumiu_do_lote(db_temporario):
    produtos_db.importar_produtos_normalizados(
        [
            {"id_externo": "0502-ME0001", "tabela_preco": "TABELA GERAL (01)", "ativo": True},
            {"id_externo": "0502-ME0002", "tabela_preco": "TABELA GERAL (01)", "ativo": True},
        ],
        reconciliar=True,
    )

    total, removidos = produtos_db.importar_produtos_normalizados(
        [{"id_externo": "0502-ME0001", "tabela_preco": "TABELA GERAL (01)", "ativo": True}],
        reconciliar=True,
    )

    assert total == 1
    assert removidos == 1
    with produtos_db._conectar() as conn:
        restantes = conn.execute("SELECT id_externo FROM produtos").fetchall()
    assert [r[0] for r in restantes] == ["0502-ME0001"]


def test_importar_produtos_normalizados_sem_reconciliar_nao_remove(db_temporario):
    produtos_db.importar_produtos_normalizados(
        [
            {"id_externo": "0502-ME0001", "tabela_preco": "TABELA GERAL (01)", "ativo": True},
            {"id_externo": "0502-ME0002", "tabela_preco": "TABELA GERAL (01)", "ativo": True},
        ],
        reconciliar=True,
    )

    total, removidos = produtos_db.importar_produtos_normalizados(
        [{"id_externo": "0502-ME0001", "tabela_preco": "TABELA GERAL (01)", "ativo": True}]
    )  # reconciliar=False (padrão)

    assert total == 1
    assert removidos == 0
    with produtos_db._conectar() as conn:
        (total_geral,) = conn.execute("SELECT COUNT(*) FROM produtos").fetchone()
    assert total_geral == 2


def test_importar_produtos_normalizados_lote_vazio_nao_reconcilia(db_temporario):
    produtos_db.importar_produtos_normalizados(
        [{"id_externo": "0502-ME0001", "tabela_preco": "TABELA GERAL (01)", "ativo": True}],
        reconciliar=True,
    )

    total, removidos = produtos_db.importar_produtos_normalizados(
        [{"id_externo": "", "tabela_preco": ""}], reconciliar=True
    )  # lote sem nenhuma linha válida (SOQL customizada quebrada, por exemplo)

    assert total == 0
    assert removidos == 0
    with produtos_db._conectar() as conn:
        (total_geral,) = conn.execute("SELECT COUNT(*) FROM produtos").fetchone()
    assert total_geral == 1  # nada foi apagado


def test_importar_produtos_normalizados_guarda_aborta_remocao_grande_demais(db_temporario):
    produtos_db.importar_produtos_normalizados(
        [
            {"id_externo": f"0502-ME{i:04d}", "tabela_preco": "TABELA GERAL (01)", "ativo": True}
            for i in range(10)
        ],
        reconciliar=True,
    )

    with pytest.raises(ValueError, match="abortada por segurança"):
        produtos_db.importar_produtos_normalizados(
            [{"id_externo": "0502-ME0000", "tabela_preco": "TABELA GERAL (01)", "ativo": True}],
            reconciliar=True,
        )  # removeria 9 de 10 (90%) — acima do limite de 50%

    with produtos_db._conectar() as conn:
        (total_geral,) = conn.execute("SELECT COUNT(*) FROM produtos").fetchone()
    assert total_geral == 10  # nada foi commitado


def test_importar_produtos_normalizados_forcar_ignora_a_trava(db_temporario):
    # Mesmo cenário do teste acima (removeria 90%, acima do limite de 50%),
    # mas com forcar=True -- usado quando o usuário já viu o aviso e
    # confirmou que quer remover mesmo assim (ex.: consulta SOQL
    # deliberadamente mais estreita, não um erro de configuração).
    produtos_db.importar_produtos_normalizados(
        [
            {"id_externo": f"0502-ME{i:04d}", "tabela_preco": "TABELA GERAL (01)", "ativo": True}
            for i in range(10)
        ],
        reconciliar=True,
    )

    total, removidos = produtos_db.importar_produtos_normalizados(
        [{"id_externo": "0502-ME0000", "tabela_preco": "TABELA GERAL (01)", "ativo": True}],
        reconciliar=True,
        forcar=True,
    )

    assert total == 1
    assert removidos == 9
    with produtos_db._conectar() as conn:
        (total_geral,) = conn.execute("SELECT COUNT(*) FROM produtos").fetchone()
    assert total_geral == 1  # a remoção foi commitada de verdade



# ------------------------------------------------------------
# sincronização com o servidor central de correções (embalagem + de/para
# de código do cliente) — ver importar_correcoes_embalagem_remotas e
# importar_de_para_cliente_remoto
# ------------------------------------------------------------
def test_importar_correcoes_embalagem_remotas_grava_e_lista(db_temporario):
    total, removidos = produtos_db.importar_correcoes_embalagem_remotas(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "dz", "fator_conversao": 12}]
    )

    assert total == 1
    assert removidos == 0
    with produtos_db._conectar() as conn:
        linha = conn.execute(
            "SELECT id_externo, tipo_embalagem, fator_conversao FROM produtos_embalagens_correcoes"
        ).fetchone()
    assert tuple(linha) == ("0502-ME0001", "DZ", 12.0)


def test_importar_correcoes_embalagem_remotas_mesma_chave_atualiza(db_temporario):
    produtos_db.importar_correcoes_embalagem_remotas(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12}]
    )
    produtos_db.importar_correcoes_embalagem_remotas(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 24}]
    )

    with produtos_db._conectar() as conn:
        linhas = conn.execute("SELECT fator_conversao FROM produtos_embalagens_correcoes").fetchall()
    assert [l[0] for l in linhas] == [24.0]


def test_importar_correcoes_embalagem_remotas_reconcilia_removendo_que_sumiu(db_temporario):
    produtos_db.importar_correcoes_embalagem_remotas(
        [
            {"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12},
            {"id_externo": "0502-ME0002", "tipo_embalagem": "DZ", "fator_conversao": 6},
        ]
    )

    total, removidos = produtos_db.importar_correcoes_embalagem_remotas(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12}]
    )

    assert total == 1
    assert removidos == 1
    with produtos_db._conectar() as conn:
        restantes = conn.execute("SELECT id_externo FROM produtos_embalagens_correcoes").fetchall()
    assert [r[0] for r in restantes] == ["0502-ME0001"]


def test_importar_correcoes_embalagem_remotas_lote_vazio_nao_reconcilia(db_temporario):
    produtos_db.importar_correcoes_embalagem_remotas(
        [{"id_externo": "0502-ME0001", "tipo_embalagem": "DZ", "fator_conversao": 12}]
    )

    total, removidos = produtos_db.importar_correcoes_embalagem_remotas([{"id_externo": "", "tipo_embalagem": ""}])

    assert total == 0
    assert removidos == 0
    with produtos_db._conectar() as conn:
        (total_geral,) = conn.execute("SELECT COUNT(*) FROM produtos_embalagens_correcoes").fetchone()
    assert total_geral == 1


def test_importar_correcoes_embalagem_remotas_guarda_aborta_remocao_grande_demais(db_temporario):
    produtos_db.importar_correcoes_embalagem_remotas(
        [
            {"id_externo": f"0502-ME{i:04d}", "tipo_embalagem": "DZ", "fator_conversao": 1}
            for i in range(10)
        ]
    )

    with pytest.raises(ValueError, match="abortada por segurança"):
        produtos_db.importar_correcoes_embalagem_remotas(
            [{"id_externo": "0502-ME0000", "tipo_embalagem": "DZ", "fator_conversao": 1}]
        )

    with produtos_db._conectar() as conn:
        (total_geral,) = conn.execute("SELECT COUNT(*) FROM produtos_embalagens_correcoes").fetchone()
    assert total_geral == 10


def test_importar_correcoes_embalagem_remotas_forcar_ignora_a_trava(db_temporario):
    produtos_db.importar_correcoes_embalagem_remotas(
        [
            {"id_externo": f"0502-ME{i:04d}", "tipo_embalagem": "DZ", "fator_conversao": 1}
            for i in range(10)
        ]
    )

    total, removidos = produtos_db.importar_correcoes_embalagem_remotas(
        [{"id_externo": "0502-ME0000", "tipo_embalagem": "DZ", "fator_conversao": 1}],
        forcar=True,
    )

    assert total == 1
    assert removidos == 9


def test_importar_de_para_cliente_remoto_grava_e_lista(db_temporario):
    total, removidos = produtos_db.importar_de_para_cliente_remoto(
        [{"cnpj_cliente": "11.222.333/0001-81", "codigo_cliente": "45522", "id_externo": "0502-ME0009999"}]
    )

    assert total == 1
    assert removidos == 0
    assert produtos_db.buscar_de_para_cliente("11222333000181", "45522") == "0502-ME0009999"


def test_importar_de_para_cliente_remoto_reconcilia_removendo_que_sumiu(db_temporario):
    produtos_db.importar_de_para_cliente_remoto(
        [
            {"cnpj_cliente": "11222333000181", "codigo_cliente": "45522", "id_externo": "0502-ME0001"},
            {"cnpj_cliente": "11222333000181", "codigo_cliente": "45523", "id_externo": "0502-ME0002"},
        ]
    )

    total, removidos = produtos_db.importar_de_para_cliente_remoto(
        [{"cnpj_cliente": "11222333000181", "codigo_cliente": "45522", "id_externo": "0502-ME0001"}]
    )

    assert total == 1
    assert removidos == 1
    assert produtos_db.buscar_de_para_cliente("11222333000181", "45523") is None


def test_importar_de_para_cliente_remoto_guarda_aborta_remocao_grande_demais(db_temporario):
    produtos_db.importar_de_para_cliente_remoto(
        [
            {"cnpj_cliente": "11222333000181", "codigo_cliente": f"{i:05d}", "id_externo": f"0502-ME{i:04d}"}
            for i in range(10)
        ]
    )

    with pytest.raises(ValueError, match="abortada por segurança"):
        produtos_db.importar_de_para_cliente_remoto(
            [{"cnpj_cliente": "11222333000181", "codigo_cliente": "00000", "id_externo": "0502-ME0000"}]
        )


def test_importar_de_para_cliente_remoto_forcar_ignora_a_trava(db_temporario):
    produtos_db.importar_de_para_cliente_remoto(
        [
            {"cnpj_cliente": "11222333000181", "codigo_cliente": f"{i:05d}", "id_externo": f"0502-ME{i:04d}"}
            for i in range(10)
        ]
    )

    total, removidos = produtos_db.importar_de_para_cliente_remoto(
        [{"cnpj_cliente": "11222333000181", "codigo_cliente": "00000", "id_externo": "0502-ME0000"}],
        forcar=True,
    )

    assert total == 1
    assert removidos == 9


def test_importar_clientes_normalizados_reconciliar_remove_que_sumiu_do_lote(db_temporario):
    produtos_db.importar_clientes_normalizados(
        [
            {"cnpj": "31838128002287", "tabela_preco": "TABELA GERAL (01)"},
            {"cnpj": "32267292000110", "tabela_preco": "TABELA GERAL (01)"},
        ],
        reconciliar=True,
    )

    total, removidos = produtos_db.importar_clientes_normalizados(
        [{"cnpj": "31838128002287", "tabela_preco": "TABELA GERAL (01)"}], reconciliar=True
    )

    assert total == 1
    assert removidos == 1
    with produtos_db._conectar() as conn:
        restantes = conn.execute("SELECT cnpj FROM clientes_tabela_preco").fetchall()
    assert [r[0] for r in restantes] == ["31838128002287"]


def test_importar_condicoes_pagamento_normalizadas_reconciliar_remove_que_sumiu_do_lote(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128002287", "plpag": "002 - 60 dias"},
        ],
        reconciliar=True,
    )

    total, removidos = produtos_db.importar_condicoes_pagamento_normalizadas(
        [{"cnpj": "31838128002287", "plpag": "001 - 28 dias"}], reconciliar=True
    )

    assert total == 1
    assert removidos == 1
    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias"]


def test_importar_vendedores_normalizados_cadastro_manual_nao_reconcilia_por_padrao(db_temporario):
    # Reproduz o fluxo real de POST /api/vendedores (cadastro manual de um
    # vendedor avulso): chama importar_vendedores_normalizados com um lote
    # parcial (só o vendedor novo), SEM reconciliar=True. Isso não pode
    # apagar os demais vendedores já cadastrados daquele cliente.
    produtos_db.importar_vendedores_normalizados(
        [
            {"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João"},
            {"cnpj": "31838128002287", "codigo_vendedor": "2050", "nome_vendedor": "Maria"},
        ],
        reconciliar=True,
        origem="salesforce",
    )

    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002287", "codigo_vendedor": "9999", "nome_vendedor": "Vendedor Manual"}]
    )  # reconciliar=False (padrão) — simula POST /api/vendedores

    vendedores = {v["codigo_vendedor"] for v in produtos_db.listar_vendedores("31838128002287")}
    assert vendedores == {"1025", "2050", "9999"}


def test_importar_vendedores_normalizados_reconciliar_nunca_apaga_cadastro_manual(db_temporario):
    # Regressão do problema real relatado: um vendedor cadastrado à mão
    # (POST /api/vendedores, origem="manual" por padrão) não pode ser
    # removido por uma sincronização Salesforce só porque ele não veio
    # naquele lote -- a reconciliação só deve mexer em quem ela mesma
    # gravou (origem="salesforce").
    produtos_db.importar_vendedores_normalizados(
        [
            {"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João"},
            {"cnpj": "31838128002287", "codigo_vendedor": "2050", "nome_vendedor": "Maria"},
        ],
        reconciliar=True,
        origem="salesforce",
    )
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002287", "codigo_vendedor": "9999", "nome_vendedor": "Vendedor Manual"}]
    )  # origem="manual" (padrão) — simula POST /api/vendedores

    # Sincronização seguinte só traz "1025" -- "2050" (salesforce) deveria
    # sumir, mas "9999" (manual) tem que sobreviver mesmo não vindo nela.
    total, removidos = produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João"}],
        reconciliar=True,
        origem="salesforce",
    )

    assert total == 1
    assert removidos == 1  # só "2050" (salesforce), não "9999" (manual)
    vendedores = {v["codigo_vendedor"] for v in produtos_db.listar_vendedores("31838128002287")}
    assert vendedores == {"1025", "9999"}


# ------------------------------------------------------------
# importar_vendedores_normalizados / listar_vendedores
# ------------------------------------------------------------
def test_importar_vendedores_normalizados_grava_e_normaliza_cnpj(db_temporario):
    linhas = [{"cnpj": "31.838.128/0022-87", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]

    total, _ = produtos_db.importar_vendedores_normalizados(linhas)

    assert total == 1
    vendedores = produtos_db.listar_vendedores("31838128002287")
    assert vendedores == [{"codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]


def test_importar_vendedores_normalizados_ignora_linha_sem_codigo(db_temporario):
    linhas = [{"cnpj": "31838128002287", "codigo_vendedor": "", "nome_vendedor": "João"}]

    total, _ = produtos_db.importar_vendedores_normalizados(linhas)

    assert total == 0


def test_importar_vendedores_normalizados_faz_upsert_nao_duplica(db_temporario):
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"}]
    )
    produtos_db.importar_vendedores_normalizados(
        [{"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João S. da Silva"}]
    )

    vendedores = produtos_db.listar_vendedores("31838128002287")
    assert vendedores == [{"codigo_vendedor": "1025", "nome_vendedor": "João S. da Silva"}]


def test_importar_vendedores_normalizados_permite_varios_por_cliente(db_temporario):
    produtos_db.importar_vendedores_normalizados(
        [
            {"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"},
            {"cnpj": "31838128002287", "codigo_vendedor": "2050", "nome_vendedor": "Maria Souza"},
        ]
    )

    vendedores = produtos_db.listar_vendedores("31838128002287")
    assert len(vendedores) == 2
    assert {v["codigo_vendedor"] for v in vendedores} == {"1025", "2050"}


def test_listar_vendedores_vazio_quando_cliente_sem_vendedor(db_temporario):
    assert produtos_db.listar_vendedores("31838128002287") == []


# ------------------------------------------------------------
# importar_condicoes_pagamento_normalizadas / listar_condicoes_pagamento
# ------------------------------------------------------------
def test_importar_condicoes_pagamento_normalizadas_grava_e_normaliza_cnpj(db_temporario):
    linhas = [{"cnpj": "31.838.128/0022-87", "plpag": "001 - 28 dias"}]

    total, _ = produtos_db.importar_condicoes_pagamento_normalizadas(linhas)

    assert total == 1
    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias"]


def test_importar_condicoes_pagamento_normalizadas_ignora_linha_sem_plpag(db_temporario):
    linhas = [{"cnpj": "31838128002287", "plpag": ""}]

    total, _ = produtos_db.importar_condicoes_pagamento_normalizadas(linhas)

    assert total == 0


def test_importar_condicoes_pagamento_normalizadas_nao_duplica(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas([{"cnpj": "31838128002287", "plpag": "001 - 28 dias"}])
    produtos_db.importar_condicoes_pagamento_normalizadas([{"cnpj": "31838128002287", "plpag": "001 - 28 dias"}])

    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias"]


# ------------------------------------------------------------
# fazer_backup_diario
# ------------------------------------------------------------
@pytest.fixture()
def pasta_backups_db_temporaria(tmp_path, monkeypatch):
    pasta = tmp_path / "db_backups"
    monkeypatch.setattr(produtos_db, "PASTA_BACKUPS_DB", pasta)
    return pasta


def test_fazer_backup_diario_cria_copia(db_com_dados, pasta_backups_db_temporaria):
    destino = produtos_db.fazer_backup_diario()

    assert destino is not None
    assert destino.exists()
    assert destino.parent == pasta_backups_db_temporaria

    # A cópia precisa ser um banco válido e consistente, não um arquivo
    # qualquer — confirma lendo dados reais dela.
    conn = sqlite3.connect(destino)
    try:
        total = conn.execute("SELECT COUNT(*) FROM produtos").fetchone()[0]
    finally:
        conn.close()
    assert total > 0


def test_fazer_backup_diario_nao_duplica_no_mesmo_dia(db_com_dados, pasta_backups_db_temporaria):
    primeiro = produtos_db.fazer_backup_diario()
    segundo = produtos_db.fazer_backup_diario()

    assert primeiro == segundo
    assert len(list(pasta_backups_db_temporaria.glob("produtos_*.db"))) == 1


def test_fazer_backup_diario_sem_banco_nao_cria_nada(db_temporario, pasta_backups_db_temporaria):
    db_temporario.unlink()

    assert produtos_db.fazer_backup_diario() is None
    assert not pasta_backups_db_temporaria.exists()


def test_fazer_backup_diario_remove_backups_excedentes(db_com_dados, pasta_backups_db_temporaria):
    pasta_backups_db_temporaria.mkdir(parents=True)
    for i in range(produtos_db.RETENCAO_BACKUPS_DB + 5):
        (pasta_backups_db_temporaria / f"produtos_202501{i:02d}.db").write_bytes(b"x")

    produtos_db.fazer_backup_diario()

    restantes = sorted(p.name for p in pasta_backups_db_temporaria.glob("produtos_*.db"))
    assert len(restantes) == produtos_db.RETENCAO_BACKUPS_DB
    # Mantém os mais recentes (nome de hoje) e descarta os mais antigos.
    assert restantes[-1].startswith(f"produtos_{datetime.now(produtos_db.FUSO_HORARIO_LOCAL):%Y%m%d}")


def test_importar_condicoes_pagamento_normalizadas_permite_varias_por_cliente(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128002287", "plpag": "002 - 30 dias"},
        ]
    )

    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias", "002 - 30 dias"]


def test_listar_condicoes_pagamento_vazio_quando_cliente_sem_condicao(db_temporario):
    assert produtos_db.listar_condicoes_pagamento("31838128002287") == []


def test_listar_condicoes_pagamento_oculta_bonificacao_com_cedilha(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128002287", "plpag": "099 - BONIFICAÇÃO"},
        ]
    )

    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias"]


def test_listar_condicoes_pagamento_oculta_bonificacao_sem_cedilha(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128002287", "plpag": "099 - BONIFICACAO"},
        ]
    )

    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias"]


def test_listar_condicoes_pagamento_oculta_bonificacao_minuscula(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128002287", "plpag": "bonificação especial"},
        ]
    )

    assert produtos_db.listar_condicoes_pagamento("31838128002287") == ["001 - 28 dias"]


# ------------------------------------------------------------
# listar_vendedores_varios / listar_condicoes_pagamento_varios
# (filiais da mesma raiz de CNPJ no mesmo lote)
# ------------------------------------------------------------
def test_listar_vendedores_varios_combina_filiais_sem_duplicar(db_temporario):
    produtos_db.importar_vendedores_normalizados(
        [
            {"cnpj": "31838128002287", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"},
            {"cnpj": "31838128000403", "codigo_vendedor": "1025", "nome_vendedor": "João da Silva"},
            {"cnpj": "31838128000403", "codigo_vendedor": "2050", "nome_vendedor": "Maria Souza"},
        ]
    )

    vendedores = produtos_db.listar_vendedores_varios(["31838128002287", "31838128000403"])

    assert vendedores == [
        {"codigo_vendedor": "1025", "nome_vendedor": "João da Silva"},
        {"codigo_vendedor": "2050", "nome_vendedor": "Maria Souza"},
    ]


def test_listar_vendedores_varios_lista_vazia(db_temporario):
    assert produtos_db.listar_vendedores_varios([]) == []
    assert produtos_db.listar_vendedores_varios(["31838128002287"]) == []


def test_listar_condicoes_pagamento_varios_combina_filiais_sem_duplicar(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128000403", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128000403", "plpag": "002 - 30 dias"},
        ]
    )

    condicoes = produtos_db.listar_condicoes_pagamento_varios(["31838128002287", "31838128000403"])

    assert condicoes == ["001 - 28 dias", "002 - 30 dias"]


def test_listar_condicoes_pagamento_varios_oculta_bonificacao(db_temporario):
    produtos_db.importar_condicoes_pagamento_normalizadas(
        [
            {"cnpj": "31838128002287", "plpag": "001 - 28 dias"},
            {"cnpj": "31838128000403", "plpag": "099 - BONIFICAÇÃO"},
        ]
    )

    condicoes = produtos_db.listar_condicoes_pagamento_varios(["31838128002287", "31838128000403"])

    assert condicoes == ["001 - 28 dias"]


def test_listar_condicoes_pagamento_varios_lista_vazia(db_temporario):
    assert produtos_db.listar_condicoes_pagamento_varios([]) == []


# ------------------------------------------------------------
# registrar_pedido_processado / relatorio_* (histórico para /relatorios)
# ------------------------------------------------------------
def test_registrar_pedido_processado_grava_cabecalho_e_itens(db_temporario):
    pedido_id = produtos_db.registrar_pedido_processado(
        numero_pedido="123456",
        cnpj_cliente="31838128002287",
        razao_social="CLIENTE TESTE LTDA",
        vendedor="8888",
        condicao_pagamento="RPPI - 55 DIAS",
        arquivo_origem="pedido.eml",
        itens_pedido=[
            {
                "codigo_acrus": "21996", "codigo_produto": "0502-ME0006867", "ean": "78922693",
                "descricao": "PRODUTO A", "quantidade": 8, "preco_unitario": 14.98, "valor_total": 119.84,
            },
        ],
        itens_critica=[
            {
                "codigo_acrus": "9248", "codigo_produto": "0502-ABC123", "ean": "",
                "descricao": "PRODUTO B", "quantidade": 2, "preco_pedido": 9.5, "valor_total_pedido": 19.0,
                "preco_tabela": 8.0, "valor_total_tabela": 16.0, "critica": "Item inativo",
            },
        ],
    )

    assert pedido_id > 0

    pedidos = produtos_db.relatorio_pedidos()
    assert len(pedidos) == 1
    assert pedidos[0]["numero_pedido"] == "123456"
    assert pedidos[0]["razao_social"] == "CLIENTE TESTE LTDA"
    assert pedidos[0]["gerou_pedido"] == 1
    assert pedidos[0]["gerou_critica"] == 1
    assert pedidos[0]["valor_total_pedido"] == pytest.approx(119.84)
    assert pedidos[0]["valor_total_critica"] == pytest.approx(19.0)
    assert pedidos[0]["valor_total_critica_liquida"] == pytest.approx(19.0)


def test_registrar_pedido_processado_reprocessar_mesmo_pedido_substitui_nao_duplica(db_temporario):
    # Mesmo numero_pedido + cnpj_cliente duas vezes (ex.: usuário reprocessa
    # por engano, ou pra corrigir vendedor/condição) -- não pode duplicar no
    # histórico, senão os relatórios agregados (conferência/auditoria) ficam
    # inflados contando o mesmo pedido mais de uma vez.
    produtos_db.registrar_pedido_processado(
        "123456", "31838128002287", "CLIENTE TESTE LTDA", "8888", "RPPI - 55 DIAS", "pedido_v1.eml",
        itens_pedido=[{
            "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
            "quantidade": 1, "preco_unitario": 10, "valor_total": 10,
        }],
        itens_critica=[],
    )
    pedido_id_2 = produtos_db.registrar_pedido_processado(
        "123456", "31838128002287", "CLIENTE TESTE LTDA", "9999", "RPPI - 30 DIAS", "pedido_v2.eml",
        itens_pedido=[{
            "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "D2",
            "quantidade": 1, "preco_unitario": 50, "valor_total": 50,
        }],
        itens_critica=[],
    )

    pedidos = produtos_db.relatorio_pedidos()
    assert len(pedidos) == 1  # não duplicou
    assert pedidos[0]["vendedor"] == "9999"  # ficou o mais recente
    assert pedidos[0]["arquivo_origem"] == "pedido_v2.eml"
    assert pedidos[0]["valor_total_pedido"] == pytest.approx(50.0)

    itens = produtos_db.relatorio_produtos()
    assert len(itens) == 1
    assert itens[0]["codigo_produto"] == "P2"  # itens do reprocessamento anterior (P1) também saíram

    conn = produtos_db._conectar()
    total_pedidos_historico = conn.execute("SELECT COUNT(*) FROM pedidos_historico").fetchone()[0]
    total_itens_orfaos = conn.execute(
        "SELECT COUNT(*) FROM itens_historico WHERE pedido_historico_id NOT IN "
        "(SELECT id FROM pedidos_historico)"
    ).fetchone()[0]
    conn.close()
    assert total_pedidos_historico == 1
    assert total_itens_orfaos == 0  # itens do registro antigo foram removidos junto, não ficaram órfãos


def test_registrar_pedido_processado_mesmo_numero_cnpj_diferente_nao_substitui(db_temporario):
    # numero_pedido pode colidir entre clientes diferentes (numeração de
    # pedido é do sistema do cliente, não controlada por este app) -- só
    # substitui quando numero_pedido E cnpj_cliente são iguais.
    produtos_db.registrar_pedido_processado(
        "123456", "cnpjA", "Cliente A", "8888", "cond", "a.eml",
        itens_pedido=[{
            "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
            "quantidade": 1, "preco_unitario": 10, "valor_total": 10,
        }],
        itens_critica=[],
    )
    produtos_db.registrar_pedido_processado(
        "123456", "cnpjB", "Cliente B", "8888", "cond", "b.eml",
        itens_pedido=[{
            "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "D2",
            "quantidade": 1, "preco_unitario": 20, "valor_total": 20,
        }],
        itens_critica=[],
    )

    pedidos = produtos_db.relatorio_pedidos()
    assert len(pedidos) == 2


def test_registrar_pedido_processado_valor_liquido_exclui_mantido_por_divergencia(db_temporario):
    produtos_db.registrar_pedido_processado(
        "123456", "31838128002287", "CLIENTE TESTE LTDA", "8888", "RPPI - 55 DIAS", "pedido.eml",
        itens_pedido=[],
        itens_critica=[
            {
                "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "Cortado",
                "quantidade": 2, "preco_pedido": 9.5, "valor_total_pedido": 19.0,
                "critica": "Sem estoque", "mantido_por_divergencia": False,
            },
            {
                "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "Mantido",
                "quantidade": 3, "preco_pedido": 10.0, "valor_total_pedido": 30.0,
                "critica": "Divergência de preço - Preço de tabela, maior que o preço do cliente",
                "mantido_por_divergencia": True,
            },
        ],
    )

    pedidos = produtos_db.relatorio_pedidos()
    assert len(pedidos) == 1
    assert pedidos[0]["valor_total_critica"] == pytest.approx(49.0)  # 19 + 30, tudo que foi pra Crítica
    assert pedidos[0]["valor_total_critica_liquida"] == pytest.approx(19.0)  # só o que não foi mantido


def test_relatorio_criticas_traz_linha_do_item_cortado(db_temporario):
    produtos_db.registrar_pedido_processado(
        "123456", "31838128002287", "CLIENTE TESTE LTDA", "8888", "RPPI - 55 DIAS", "pedido.eml",
        itens_pedido=[],
        itens_critica=[
            {
                "codigo_acrus": "9248", "codigo_produto": "0502-ABC123", "ean": "",
                "descricao": "PRODUTO B", "quantidade": 2, "preco_pedido": 9.5, "valor_total_pedido": 19.0,
                "preco_tabela": 8.0, "valor_total_tabela": 16.0, "critica": "Item inativo",
            },
        ],
    )

    linhas = produtos_db.relatorio_criticas()
    assert len(linhas) == 1
    assert linhas[0]["numero_pedido"] == "123456"
    assert linhas[0]["codigo_produto"] == "0502-ABC123"
    assert linhas[0]["motivo_critica"] == "Item inativo"
    assert linhas[0]["preco_tabela"] == 8.0


def test_relatorio_criticas_traz_quantidade_pedida_e_atendida(db_temporario):
    produtos_db.registrar_pedido_processado(
        "123456", "31838128002287", "CLIENTE TESTE LTDA", "8888", "RPPI - 55 DIAS", "pedido.eml",
        itens_pedido=[],
        itens_critica=[
            {
                "codigo_acrus": "9248", "codigo_produto": "0502-ABC123", "ean": "",
                "descricao": "PRODUTO B", "quantidade": 3, "preco_pedido": 9.5, "valor_total_pedido": 28.5,
                "preco_tabela": 8.0, "valor_total_tabela": 24.0, "critica": "Estoque insuficiente",
                "quantidade_pedida": 12, "quantidade_atendida": 9,
            },
        ],
    )

    linhas = produtos_db.relatorio_criticas()
    assert len(linhas) == 1
    assert linhas[0]["quantidade_pedida"] == 12
    assert linhas[0]["quantidade_atendida"] == 9
    assert linhas[0]["quantidade"] == 3


def test_relatorio_criticas_filtra_por_numero_pedido(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "8888", "cond", "a.eml", [],
        [{
            "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
            "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 1, "preco_tabela": 1,
            "valor_total_tabela": 1, "critica": "Sem estoque",
        }],
    )
    produtos_db.registrar_pedido_processado(
        "222", "cnpjB", "Cliente B", "8888", "cond", "b.eml", [],
        [{
            "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "D2",
            "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 1, "preco_tabela": 1,
            "valor_total_tabela": 1, "critica": "Sem estoque",
        }],
    )

    linhas = produtos_db.relatorio_criticas({"numero_pedido": "111"})
    assert len(linhas) == 1
    assert linhas[0]["numero_pedido"] == "111"


def test_relatorio_clientes_agrega_por_cnpj(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "8888", "cond", "a.eml",
        [{
            "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
            "quantidade": 1, "preco_unitario": 10, "valor_total": 10,
        }],
        [],
    )
    produtos_db.registrar_pedido_processado(
        "222", "cnpjA", "Cliente A", "8888", "cond", "a2.eml",
        [{
            "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
            "quantidade": 1, "preco_unitario": 20, "valor_total": 20,
        }],
        [],
    )

    clientes = produtos_db.relatorio_clientes()
    assert len(clientes) == 1
    assert clientes[0]["cnpj_cliente"] == "cnpjA"
    assert clientes[0]["total_pedidos"] == 2
    assert clientes[0]["valor_total_pedido"] == pytest.approx(30.0)


def test_relatorio_produtos_conta_vezes_criticado(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "8888", "cond", "a.eml",
        [{
            "codigo_acrus": "9", "codigo_produto": "P9", "ean": "", "descricao": "PRODUTO X",
            "quantidade": 1, "preco_unitario": 10, "valor_total": 10,
        }],
        [{
            "codigo_acrus": "9", "codigo_produto": "P9", "ean": "", "descricao": "PRODUTO X",
            "quantidade": 1, "preco_pedido": 5, "valor_total_pedido": 5, "preco_tabela": 10,
            "valor_total_tabela": 10, "critica": "Sem estoque",
        }],
    )

    produtos = produtos_db.relatorio_produtos()
    assert len(produtos) == 1
    assert produtos[0]["codigo_produto"] == "P9"
    assert produtos[0]["vezes_criticado"] == 1
    assert produtos[0]["total_linhas"] == 2
    assert produtos[0]["valor_total"] == pytest.approx(15.0)


def test_relatorio_motivos_critica_agrupa_pelo_texto_combinado(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "8888", "cond", "a.eml", [],
        [
            {
                "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
                "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 10, "preco_tabela": 1,
                "valor_total_tabela": 1, "critica": "Sem estoque",
            },
            {
                "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "D2",
                "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 5, "preco_tabela": 1,
                "valor_total_tabela": 1, "critica": "Sem estoque",
            },
            {
                "codigo_acrus": "3", "codigo_produto": "P3", "ean": "", "descricao": "D3",
                "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 1, "preco_tabela": 1,
                "valor_total_tabela": 1, "critica": "Item inativo",
            },
        ],
    )

    motivos = produtos_db.relatorio_motivos_critica()
    por_motivo = {m["motivo_critica"]: m for m in motivos}
    assert por_motivo["Sem estoque"]["total_itens"] == 2
    assert por_motivo["Sem estoque"]["valor_total_perdido"] == pytest.approx(15.0)
    assert por_motivo["Item inativo"]["total_itens"] == 1


def test_relatorio_produtos_criticados_ordena_por_valor_perdido(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "8888", "cond", "a.eml",
        itens_pedido=[],
        itens_critica=[
            {
                "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
                "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 5, "preco_tabela": 1,
                "valor_total_tabela": 1, "critica": "Sem estoque",
            },
            {
                "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
                "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 5, "preco_tabela": 1,
                "valor_total_tabela": 1, "critica": "Sem estoque",
            },
            {
                "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "D2",
                "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 20, "preco_tabela": 1,
                "valor_total_tabela": 1, "critica": "Item inativo",
            },
        ],
    )

    produtos = produtos_db.relatorio_produtos_criticados()
    assert len(produtos) == 2
    # P2 perdeu mais valor (20) mesmo tendo sido criticado só 1 vez, contra
    # P1 (2 vezes, 10 no total) — ordenado por valor perdido, não frequência.
    assert produtos[0]["codigo_produto"] == "P2"
    assert produtos[0]["vezes_criticado"] == 1
    assert produtos[0]["valor_total_perdido"] == pytest.approx(20.0)
    assert produtos[1]["codigo_produto"] == "P1"
    assert produtos[1]["vezes_criticado"] == 2
    assert produtos[1]["valor_total_perdido"] == pytest.approx(10.0)


def test_relatorio_clientes_taxa_critica_calcula_percentual(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "8888", "cond", "a.eml",
        itens_pedido=[{
            "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
            "quantidade": 1, "preco_unitario": 10, "valor_total": 10,
        }],
        itens_critica=[],
    )
    produtos_db.registrar_pedido_processado(
        "222", "cnpjA", "Cliente A", "8888", "cond", "a2.eml",
        itens_pedido=[],
        itens_critica=[{
            "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "D2",
            "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 7, "preco_tabela": 1,
            "valor_total_tabela": 1, "critica": "Sem estoque",
        }],
    )

    clientes = produtos_db.relatorio_clientes_taxa_critica()
    assert len(clientes) == 1
    assert clientes[0]["cnpj_cliente"] == "cnpjA"
    assert clientes[0]["total_pedidos"] == 2
    assert clientes[0]["pedidos_com_critica"] == 1
    assert clientes[0]["taxa_critica_pct"] == pytest.approx(50.0)
    assert clientes[0]["valor_total_critica"] == pytest.approx(7.0)


def test_relatorio_vendedores_taxa_critica_calcula_percentual(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "1025", "cond", "a.eml",
        itens_pedido=[{
            "codigo_acrus": "1", "codigo_produto": "P1", "ean": "", "descricao": "D1",
            "quantidade": 1, "preco_unitario": 10, "valor_total": 10,
        }],
        itens_critica=[],
    )
    produtos_db.registrar_pedido_processado(
        "222", "cnpjB", "Cliente B", "1025", "cond", "b.eml",
        itens_pedido=[],
        itens_critica=[{
            "codigo_acrus": "2", "codigo_produto": "P2", "ean": "", "descricao": "D2",
            "quantidade": 1, "preco_pedido": 1, "valor_total_pedido": 3, "preco_tabela": 1,
            "valor_total_tabela": 1, "critica": "Sem estoque",
        }],
    )

    vendedores = produtos_db.relatorio_vendedores_taxa_critica()
    assert len(vendedores) == 1
    assert vendedores[0]["vendedor"] == "1025"
    assert vendedores[0]["total_pedidos"] == 2
    assert vendedores[0]["pedidos_com_critica"] == 1
    assert vendedores[0]["taxa_critica_pct"] == pytest.approx(50.0)
    assert vendedores[0]["valor_total_critica"] == pytest.approx(3.0)


def test_relatorio_pedidos_filtra_por_data(db_temporario, monkeypatch):
    monkeypatch.setattr(produtos_db, "_agora_local", lambda: "2026-01-01T10:00:00-03:00")
    produtos_db.registrar_pedido_processado("111", "cnpjA", "A", "8888", "cond", "a.eml", [], [])

    monkeypatch.setattr(produtos_db, "_agora_local", lambda: "2026-02-01T10:00:00-03:00")
    produtos_db.registrar_pedido_processado("222", "cnpjB", "B", "8888", "cond", "b.eml", [], [])

    resultado = produtos_db.relatorio_pedidos({"data_inicio": "2026-01-15"})
    assert [p["numero_pedido"] for p in resultado] == ["222"]


def test_relatorio_pedidos_filtra_por_cnpj_raiz(db_temporario):
    # "11222333000181" e "11222333000262" são duas filiais da MESMA
    # empresa (raiz "11222333", os 8 primeiros dígitos) — o filtro pela
    # raiz tem que trazer as duas, e não trazer uma empresa diferente.
    produtos_db.registrar_pedido_processado("111", "11222333000181", "Filial A", "8888", "cond", "a.eml", [], [])
    produtos_db.registrar_pedido_processado("222", "11222333000262", "Filial B", "8888", "cond", "b.eml", [], [])
    produtos_db.registrar_pedido_processado("333", "99888777000199", "Outra Empresa", "8888", "cond", "c.eml", [], [])

    resultado = produtos_db.relatorio_pedidos({"cnpj_raiz": "11222333"})

    assert {p["numero_pedido"] for p in resultado} == {"111", "222"}


def test_relatorio_pedidos_filtra_por_cnpj_raiz_aceita_com_pontuacao(db_temporario):
    # Mesmo que o usuário digite a raiz com pontuação (ex.: colada do
    # começo de um CNPJ formatado), o filtro funciona igual.
    produtos_db.registrar_pedido_processado("111", "11222333000181", "Filial A", "8888", "cond", "a.eml", [], [])

    resultado = produtos_db.relatorio_pedidos({"cnpj_raiz": "11.222.333"})

    assert [p["numero_pedido"] for p in resultado] == ["111"]


def test_relatorio_pedidos_filtra_por_produto(db_temporario):
    produtos_db.registrar_pedido_processado(
        "111", "cnpjA", "Cliente A", "8888", "cond", "a.eml",
        [{
            "codigo_acrus": "1", "codigo_produto": "0502-ME0001", "ean": "",
            "descricao": "PRODUTO ALVO", "quantidade": 1, "preco_unitario": 10, "valor_total": 10,
        }],
        [],
    )
    produtos_db.registrar_pedido_processado(
        "222", "cnpjB", "Cliente B", "8888", "cond", "b.eml",
        [{
            "codigo_acrus": "2", "codigo_produto": "0502-ME0002", "ean": "",
            "descricao": "OUTRO PRODUTO", "quantidade": 1, "preco_unitario": 20, "valor_total": 20,
        }],
        [],
    )

    resultado = produtos_db.relatorio_pedidos({"produto": "ME0001"})
    assert [p["numero_pedido"] for p in resultado] == ["111"]

    resultado_descricao = produtos_db.relatorio_pedidos({"produto": "ALVO"})
    assert [p["numero_pedido"] for p in resultado_descricao] == ["111"]
