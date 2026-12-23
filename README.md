# Exporta Pedido

Este projeto converte arquivos `.eml`, `.msg` ou `.pdf` ("Pedido de Compras", relatório Consinco) de pedidos em planilhas Excel (`.xlsx`).

A descricao tecnica detalhada, incluindo as regras de negocio do processo de faltas, esta em [DOCUMENTACAO_TECNICA.md](DOCUMENTACAO_TECNICA.md).

## Como usar localmente

### Opção 1: Executável pronto
1. Abra a pasta do projeto.
2. Execute `start_app.bat`.
3. Abra o navegador em `http://127.0.0.1:5000/`.

### Opção 2: Executar com Python
1. Crie um ambiente virtual (opcional, recomendado):
   ```powershell
   python -m venv venv
   .\venv\Scripts\Activate.ps1
   ```
2. Instale dependências:
   ```powershell
   pip install -r requirements.txt
   ```
3. Execute a aplicação:
   ```powershell
   python web_app.py
   ```
4. Abra `http://127.0.0.1:5000/`

## Arquivos principais

- `web_app.py`: aplicação Flask (interface web)
- `app.py`: processamento em lote (lê `.eml`/`.msg`/`.pdf` da pasta `Pedido/`, gera `.xlsx` em `Excel/` e move o arquivo para `Compilado/`)
- `pedido_parser.py`: lógica de extração dos pedidos e geração da planilha, compartilhada entre `web_app.py` e `app.py`
- `produtos_db.py`: cadastro de produtos e relação cliente↔tabela de preço (SQLite, `produtos.db`), usado para validar os itens do pedido
- `requirements.txt`: dependências Python
- `requirements-dev.txt`: dependências para desenvolvimento/testes (inclui `pytest`)
- `tests/`: testes automatizados
- `scripts/debug/`: scripts avulsos usados para inspecionar/comparar `.xlsx` durante o desenvolvimento (não fazem parte do app)
- `dist\web_app\web_app.exe`: executável gerado pelo PyInstaller
- `start_app.bat`: script para iniciar o aplicativo localmente

## Validação de itens contra o cadastro

Em `http://127.0.0.1:5000/atualizacoes` é possível manter o cadastro atualizado, por planilha manual (Produtos e Clientes) ou sincronizando direto com o Salesforce (Produtos, Clientes, Vendedores, Condições de Pagamento):

- Export de produtos (Salesforce, `.xlsx`): EAN, ID Externo, Tabela de Preço, Ativo, Qtd. em Estoque, etc. Cada upload atualiza o cadastro por `(ID Externo, Tabela de Preço)` — sem apagar o restante.
- Relação CNPJ ↔ Tabela de Preço (`.xlsx`, colunas "CNPJ" e "Tabela de Preço"): usada para saber qual tabela vale para o cliente do pedido.

Ao gerar a planilha do pedido, cada item é cruzado com esse cadastro só pela Ref (o EAN do e-mail nunca é usado para localizar o produto — decisão de negócio, ver DOCUMENTACAO_TECNICA.md seção 4). Item não encontrado tem a linha inteira com a fonte em vermelho. Sem nenhum cadastro importado, a planilha é gerada normalmente, sem marcações.

Itens encontrados como inativos ou com estoque zero são retirados da planilha principal e gravados em uma planilha separada (colunas Número do Pedido, Código do Produto, Descrição do Produto, Quantidade do Pedido, Valor Unitário e Crítica), usando o nome `Critica_(numero_do_pedido)_(cnpj)_(razão social).xlsx`. Itens com estoque insuficiente (mas não zerado) não são mais cortados 100% — veja DOCUMENTACAO_TECNICA.md seção 5.2. No processamento web, essa planilha é incluída junto com a planilha do pedido no arquivo ZIP quando houver críticas.

## Outras páginas

- `http://127.0.0.1:5000/config`: ID da extensão do navegador (Salesforce Connector — ver `salesforce_connector/`), diagnóstico avançado das consultas SOQL e configurações gerais.
- `http://127.0.0.1:5000/relatorios`: dashboard do histórico de pedidos processados (Crítica, Pedidos, Clientes, Produtos, Motivos de Crítica e 3 relatórios de insights), com filtros, paginação e exportação Excel/PDF — ver DOCUMENTACAO_TECNICA.md seção 11.
- `produtos.db` tem backup automático diário em `db_backups/` (últimos 30, via API de backup do SQLite) — ver DOCUMENTACAO_TECNICA.md seção 11.

## Testes

```powershell
pip install -r requirements-dev.txt
pytest -v
```

## Observações

- O executável só funciona no Windows.
- Se você alterar o código, gere novamente o executável com PyInstaller.
