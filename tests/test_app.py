from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

import app
import produtos_db


def _montar_eml_pedido(numero_pedido: str, cnpj: str = "31.838.128/0022-87") -> bytes:
    """Mesma estrutura mínima de tests/test_web_app.py::_montar_eml_pedido —
    item com emb=4 x qtde=2 (quantidade=8), Ref fixa ME0006867."""
    html = f"""<html><body>
<p>Numero do Pedido: {numero_pedido}</p>
<p>CNPJ: {cnpj}</p>
<table><tr><td>ITENS DO PEDIDO</td></tr></table>
<table>
<tr><td>c0</td><td>21996</td><td>c2</td><td>UN</td><td>4</td><td>2</td><td>14,98</td><td>c7</td><td>c8</td><td>c9</td><td>c10</td><td>c11</td><td>c12</td></tr>
<tr><td>Ref:ME0006867</td></tr>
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


def test_processar_arquivo_desconta_estoque_entre_arquivos_do_mesmo_lote(db_temporario, tmp_path, monkeypatch):
    # Mesma regressão de tests/test_web_app.py (fluxo do navegador), mas pro
    # modo de pasta (app.py): dois ARQUIVOS da mesma rodada de main() pedindo
    # o mesmo produto não podem ser avaliados cada um contra o estoque
    # "cheio" do cadastro -- o 2º precisa ver o saldo já descontado pelo 1º.
    monkeypatch.setattr(app, "PASTA_EXCEL", tmp_path / "Excel")
    monkeypatch.setattr(app, "PASTA_COMPILADO", tmp_path / "Compilado")
    app.PASTA_EXCEL.mkdir()
    app.PASTA_COMPILADO.mkdir()

    produtos_db.importar_produtos_normalizados([
        {
            "id_externo": "0502-ME0006867", "tabela_preco": "TABELA A", "ean": "78922693",
            "nome_produto": "PRODUTO TESTE", "preco_unitario": 10.0, "qtd_estoque": 10, "ativo": True,
        },
    ])

    caminho1 = tmp_path / "pedido1.eml"
    caminho1.write_bytes(_montar_eml_pedido("111111"))
    caminho2 = tmp_path / "pedido2.eml"
    caminho2.write_bytes(_montar_eml_pedido("222222"))

    estoque_remanescente_lote: dict = {}
    app.processar_arquivo(caminho1, estoque_remanescente_lote)
    app.processar_arquivo(caminho2, estoque_remanescente_lote)

    wb1 = load_workbook(app.PASTA_EXCEL / "Pedido_111111_31838128002287.xlsx")
    linha1 = next(wb1.active.iter_rows(min_row=2, values_only=True))
    assert linha1[7] == 8  # pedido 1 cabe inteiro (8 <= 10)

    wb2 = load_workbook(app.PASTA_EXCEL / "Pedido_222222_31838128002287.xlsx")
    linha2 = next(wb2.active.iter_rows(min_row=2, values_only=True))
    assert linha2[7] == 2  # só sobrou 2 (10-8) -> floor(2*1.0)=2, não floor(10*1.0)=10

    assert estoque_remanescente_lote["0502-ME0006867"] == 0  # 2 restantes - 2 consumidos
