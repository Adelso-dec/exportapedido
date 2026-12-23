from pathlib import Path
from pedido_parser import parsear_arquivo_pedido

caminho = Path("Pedido/PEDIDO COTY - 02 FECHAMENTO.pdf")
conteudo = caminho.read_bytes()

resultado = parsear_arquivo_pedido(caminho.name, conteudo)
pedidos = resultado.get("pedidos", [])

total_geral = 0.0
total_linhas = 0
total_unidades = 0.0
for p in pedidos:
    soma_pedido = 0.0
    unidades_pedido = 0.0
    for item in p["itens"]:
        qtd = item.get("quantidade")
        preco = item.get("preco_pedido")
        if qtd is not None and preco is not None:
            soma_pedido += qtd * preco
        if qtd is not None:
            unidades_pedido += qtd
    total_geral += soma_pedido
    total_linhas += len(p["itens"])
    total_unidades += unidades_pedido
    print(f"{p['numero_pedido']}: {len(p['itens'])} linhas, {unidades_pedido:.0f} unidades, R$ {soma_pedido:.2f}")

print()
print("TOTAL DE PEDIDOS:", len(pedidos))
print("TOTAL DE LINHAS DE ITEM:", total_linhas)
print(f"TOTAL DE UNIDADES (soma das quantidades): {total_unidades:.0f}")
print(f"TOTAL GERAL (valor): R$ {total_geral:.2f}")
