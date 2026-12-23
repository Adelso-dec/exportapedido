"""Configuração do lado Flask da integração com o Salesforce Connector.

A extensão do navegador (salesforce_connector/) não é acessível a partir do
Python: quem conversa com ela via chrome.runtime.sendMessage é o JavaScript
da própria página /cadastro. Este módulo só guarda o que o Flask precisa
saber para servir essa página corretamente (ID da extensão a usar).
"""
import app_paths

# Arquivo de texto simples com o ID configurado pelo usuário final em
# /cadastro (clicar no ícone da extensão copia o ID; colar e salvar grava
# aqui). Se não existir, vale a constante abaixo.
EXTENSION_ID_PATH = app_paths.DADOS_DIR / "salesforce_extension_id.txt"

# Usado só quando EXTENSION_ID_PATH não existe (ex.: alguém prefere fixar
# via código em vez de configurar pela tela). Deixe vazio por padrão.
SALESFORCE_EXTENSION_ID = ""


def obter_extension_id() -> str:
    """ID da extensão em uso: o salvo em /cadastro (se houver e não estiver
    vazio), senão a constante SALESFORCE_EXTENSION_ID.
    """
    if EXTENSION_ID_PATH.exists():
        texto = EXTENSION_ID_PATH.read_text(encoding="utf-8").strip()
        if texto:
            return texto
    return SALESFORCE_EXTENSION_ID


def salvar_extension_id(valor: str) -> str:
    """Grava o ID configurado pelo usuário. Levanta ValueError se vazio."""
    texto = (valor or "").strip()
    if not texto:
        raise ValueError("O ID da extensão não pode ficar vazio.")
    EXTENSION_ID_PATH.write_text(texto, encoding="utf-8")
    return texto
