from email import policy
from email.parser import BytesParser
from pathlib import Path
import extract_msg

from bs4 import BeautifulSoup
from openpyxl import Workbook
import re

# Arquivo de entrada
ARQUIVO_EMAIL = "Pedido.eml"


def obter_html_da_mensagem(path: Path) -> str:
    if path.suffix.lower() == ".eml":
        with path.open("rb") as f:
            msg = BytesParser(policy=policy.default).parse(f)

        for part in msg.walk():
            if part.get_content_type() == "text/html":
                return part.get_content()

        raise Exception("Não foi encontrado HTML no arquivo .eml.")

    if path.suffix.lower() == ".msg":
        mensagem = extract_msg.Message(str(path))
        try:
            html = mensagem.htmlBody
            if not html:
                raise Exception("Não foi encontrado HTML no arquivo .msg.")
            return html
        finally:
            mensagem.close()

    raise Exception("Tipo de arquivo não suportado.")


# ------------------------------------------------------------
# Lê o arquivo
# ------------------------------------------------------------
path = Path(ARQUIVO_EMAIL)
html = obter_html_da_mensagem(path)

if html is None:
    raise Exception("Não foi encontrado HTML no arquivo de entrada.")

# ------------------------------------------------------------
# HTML
# ------------------------------------------------------------
soup = BeautifulSoup(html, "lxml")

# ------------------------------------------------------------
# Obtém o número do pedido
# ------------------------------------------------------------
texto_email = soup.get_text(" ", strip=True)

match = re.search(
    r"Número\s*do\s*Pedido\s*:?\s*(\d+)",
    texto_email,
    re.IGNORECASE
)

if match:
    numero_pedido = match.group(1)
else:
    numero_pedido = "SEM_NUMERO"

ARQUIVO_SAIDA = f"Pedido_{numero_pedido}.xlsx"

# ------------------------------------------------------------
# Procura a tabela dos produtos
# ------------------------------------------------------------
tabelas = soup.find_all("table")

tabela_produtos = None

for tabela in tabelas:
    texto = tabela.get_text(" ", strip=True).upper()

    if "ITENS DO PEDIDO" in texto:
        tabela_produtos = tabela.find_next("table")
        break

if tabela_produtos is None:
    raise Exception("Tabela dos produtos não encontrada.")

# ------------------------------------------------------------
# Daqui para frente o restante do seu código permanece igual...
# ------------------------------------------------------------