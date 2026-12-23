from pathlib import Path
import shutil

from logging_config import setup_logging
from pedido_parser import (
    avaliar_falta,
    criar_planilha_faltas,
    criar_planilha_pedido,
    escolher_embalagem_exportacao,
    gerar_nome_arquivo_critica,
    gerar_nome_arquivo_pedido,
    parsear_arquivo_pedido,
)
import produtos_db

logger = setup_logging("exporta_pedido.batch")

# ------------------------------------------------------------
# Diretórios
# ------------------------------------------------------------
PASTA_PEDIDOS = Path("Pedido")
PASTA_EXCEL = Path("Excel")
PASTA_COMPILADO = Path("Compilado")

for pasta in (PASTA_EXCEL, PASTA_COMPILADO):
    pasta.mkdir(exist_ok=True)


def processar_arquivo(arquivo_pedido: Path, estoque_remanescente_lote: dict) -> None:
    """Processa um .eml/.msg (sempre 1 pedido) ou .pdf (pode trazer vários
    pedidos — um por filial do cliente; ver pedido_parser.extrair_itens_de_pdf).

    `estoque_remanescente_lote` (chave: id_externo do produto) é COMPARTILHADO
    entre todas as chamadas desta função dentro do mesmo `main()` — sem isso,
    dois arquivos da mesma rodada pedindo o mesmo produto seriam avaliados
    cada um contra o estoque "cheio" do cadastro, prometendo o mesmo estoque
    duas vezes (ver mesmo mecanismo em web_app.py::_executar_processamento_pedidos).
    """
    logger.info("Processando: %s", arquivo_pedido.name)

    conteudo = arquivo_pedido.read_bytes()
    resultado = parsear_arquivo_pedido(arquivo_pedido.name, conteudo)

    if not resultado["ok"]:
        raise ValueError(resultado["erro"])

    for pedido in resultado["pedidos"]:
        numero_pedido = pedido["numero_pedido"]
        cnpj_cliente = pedido["cnpj_cliente"]
        itens = pedido["itens"]

        if not itens:
            raise ValueError(f"Pedido {numero_pedido}: nenhum item de pedido foi encontrado.")

        validacoes = None
        if produtos_db.cadastro_disponivel():
            validacoes = produtos_db.resolver_itens_com_detalhes(itens, cnpj_cliente)

        nome_pedido = gerar_nome_arquivo_pedido(
            numero_pedido, cnpj_cliente, set(), pedido.get("razao_social", "")
        )
        arquivo_saida = PASTA_EXCEL / nome_pedido
        itens_exportados = itens
        ajustados_exportados = None
        validacoes_exportadas = None
        if validacoes:
            itens_exportados = []
            ajustados_exportados = []
            validacoes_exportadas = []
            for item, validacao in zip(itens, validacoes):
                if validacao.get("encontrado") and validacao.get("id_externo"):
                    # Mesmo motivo do fluxo web: grava o código validado do
                    # cadastro, não o texto bruto extraído do e-mail.
                    item["produto"] = validacao["id_externo"]

                # Mesmo mecanismo do fluxo web: troca o estoque "cheio" do
                # cadastro pelo saldo já descontado por arquivos anteriores
                # desta mesma rodada (ver estoque_remanescente_lote acima).
                # Muda `validacao` NO LUGAR — é o mesmo objeto reaproveitado
                # mais abaixo por criar_planilha_faltas/avaliar_falta (linha
                # de "tem_faltas"), que precisam concordar sobre o estoque.
                chave_estoque = validacao.get("id_externo")
                if chave_estoque is not None:
                    if chave_estoque not in estoque_remanescente_lote:
                        estoque_remanescente_lote[chave_estoque] = validacao.get("estoque")
                    validacao["estoque"] = estoque_remanescente_lote[chave_estoque]

                eh_falta, _critica, mantido, quantidade_ajustada = avaliar_falta(item, validacao)

                if chave_estoque is not None and estoque_remanescente_lote[chave_estoque] is not None:
                    if quantidade_ajustada is not None:
                        quantidade_consumida = quantidade_ajustada
                    elif not eh_falta or mantido:
                        quantidade_consumida = item.get("quantidade") or 0
                    else:
                        quantidade_consumida = 0
                    estoque_remanescente_lote[chave_estoque] -= quantidade_consumida

                if eh_falta and quantidade_ajustada is None:
                    continue

                # Emb/Quantidade podem precisar de conversão (produto que não
                # vende em UN — ver escolher_embalagem_exportacao). Grava numa
                # CÓPIA, nunca no item original: ele é compartilhado com a
                # planilha de Falta (gerada mais abaixo a partir de `itens`,
                # não de `itens_exportados`), que precisa continuar mostrando
                # a quantidade pedida em UN pra "Valor Total Pedido" bater.
                item_exportado = item
                if quantidade_ajustada is not None:
                    # Estoque parcial (ver avaliar_falta): exporta a
                    # quantidade já reduzida, não a solicitada.
                    item_exportado = dict(item)
                    item_exportado["quantidade"] = quantidade_ajustada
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
                ajustados_exportados.append(quantidade_ajustada is not None)
                validacoes_exportadas.append(validacao)

        if itens_exportados:
            buffer = criar_planilha_pedido(
                itens_exportados, numero_pedido, validacoes=validacoes_exportadas,
                ajustados_por_estoque=ajustados_exportados,
            )
            arquivo_saida.write_bytes(buffer.getvalue())
        else:
            # Todos os itens foram cortados pra Falta — gerar um Pedido só
            # com cabeçalho e zero linhas não ajuda ninguém, então não geramos.
            # Precisa ficar rastreável mesmo assim (ver DOCUMENTACAO_TECNICA.md).
            logger.warning(
                "Pedido %s (CNPJ %s, arquivo %s): todos os itens foram para Falta — nenhum Pedido gerado.",
                numero_pedido, cnpj_cliente, arquivo_pedido.name,
            )

        if validacoes:
            faltas = criar_planilha_faltas(numero_pedido, itens, validacoes)
            tem_faltas = any(
                avaliar_falta(item, validacao)[0]
                for item, validacao in zip(itens, validacoes)
            )
            if tem_faltas:
                nome_falta = gerar_nome_arquivo_critica(numero_pedido, cnpj_cliente, pedido.get("razao_social", ""))
                (PASTA_EXCEL / nome_falta).write_bytes(faltas.getvalue())

        if itens_exportados:
            logger.info(
                "Excel gerado: %s (pedido=%s cnpj=%s itens=%d)",
                arquivo_saida, numero_pedido, cnpj_cliente, len(itens),
            )

    destino = PASTA_COMPILADO / arquivo_pedido.name
    if arquivo_pedido.exists():
        shutil.move(str(arquivo_pedido), str(destino))

    logger.info("Arquivo movido para: %s", destino)


def main() -> None:
    arquivos_pedidos = (
        sorted(PASTA_PEDIDOS.glob("*.eml"))
        + sorted(PASTA_PEDIDOS.glob("*.msg"))
        + sorted(PASTA_PEDIDOS.glob("*.pdf"))
    )

    if not arquivos_pedidos:
        logger.info("Nenhum arquivo .eml, .msg ou .pdf encontrado na pasta Pedido.")
        return

    logger.info("Iniciando processamento em lote: %d arquivo(s) encontrado(s).", len(arquivos_pedidos))

    falhas = []
    # Compartilhado entre todos os arquivos desta rodada — ver docstring de
    # processar_arquivo.
    estoque_remanescente_lote: dict = {}

    for arquivo_pedido in arquivos_pedidos:
        try:
            processar_arquivo(arquivo_pedido, estoque_remanescente_lote)
        except Exception as e:
            logger.error("Erro ao processar %s: %s", arquivo_pedido.name, e)
            falhas.append((arquivo_pedido.name, str(e)))

    sucessos = len(arquivos_pedidos) - len(falhas)
    if falhas:
        logger.warning("%d arquivo(s) não foram processados:", len(falhas))
        for nome, motivo in falhas:
            logger.warning("  - %s: %s", nome, motivo)

    logger.info("Processamento em lote concluído: %d sucesso(s), %d falha(s).", sucessos, len(falhas))


if __name__ == "__main__":
    main()
