"""Script único para gerar os fixtures de tests/fixtures/produtos_amostra.xlsx
e clientes_amostra.xlsx. Não faz parte do app; rode manualmente se precisar
regenerar os fixtures.
"""
from pathlib import Path
from openpyxl import Workbook

FIXTURES = Path(__file__).resolve().parent.parent.parent / "tests" / "fixtures"

wb = Workbook()
ws = wb.active
ws.title = "Exportação Salesforce"
ws.append([
    "EAN", "ID Externo", "Nome do Produto", "Conta Fabricante", "Tabela de Preço",
    "Embalagem", "Quantidade da Embalagem", "Preço Unitário", "Qtd. em Estoque",
    "Ativo", "Local/Depósito",
])
linhas = [
    ("1111111111111", "0502-ME0001", "PRODUTO ATIVO", "FAB A", "TABELA A", "CX", 10, 5.0, 100, True, "DEPOSITO 1"),
    ("1111111111111", "0502-ME0001", "PRODUTO ATIVO", "FAB A", "TABELA B", "CX", 10, 5.5, 100, True, "DEPOSITO 1"),
    ("2222222222222", "0502-ME0002", "PRODUTO INATIVO", "FAB A", "TABELA A", "CX", 10, 3.0, 0, False, "DEPOSITO 1"),
    ("3333333333333", "0502-ME0003", "PRODUTO POUCO ESTOQUE", "FAB A", "TABELA A", "CX", 10, 7.0, 1, True, "DEPOSITO 1"),
    ("4444444444444", "0502-ME0004", "PRODUTO SO POR EAN", "FAB A", "TABELA A", "CX", 10, 9.0, 20, True, "DEPOSITO 1"),
]
for linha in linhas:
    ws.append(linha)

wb.save(FIXTURES / "produtos_amostra.xlsx")

wb_clientes = Workbook()
ws_clientes = wb_clientes.active
ws_clientes.title = "Exportação Salesforce"
ws_clientes.append(["CNPJ", "Tabela de Preço"])
ws_clientes.append(["11222333000181", "TABELA A"])
ws_clientes.append(["99888777000162", "TABELA B"])
wb_clientes.save(FIXTURES / "clientes_amostra.xlsx")

print("Fixtures gerados em", FIXTURES)
