"""Configurações gerais da aplicação (comportamento, não cadastro),
persistidas em arquivo de texto simples — mesmo padrão de
salesforce/config.py, mas sem relação com a integração Salesforce, por
isso mora na raiz do projeto em vez do pacote salesforce/.
"""
from werkzeug.security import check_password_hash, generate_password_hash

import app_paths

# URL fixa do servidor central (ver servidor_correcoes/) usada pra checar
# se há uma versão nova do app — ao contrário da URL do "Servidor de
# correções central" (configurável, opcional), esta NÃO é editável pelo
# usuário: é infraestrutura do próprio projeto, a mesma em toda
# instalação. As rotas que ela usa aqui (/api/versao-mais-recente,
# /api/baixar-atualizacao) são públicas em leitura, sem token.
SERVIDOR_ATUALIZACOES_URL = "https://exportapedido-correcoes-r1kn.onrender.com"

# Arquivo de texto simples ("true"/"false") com a escolha do usuário em
# /cadastro. Se não existir, vale o padrão (False) — comportamento de
# sempre, preservado (ver DOCUMENTACAO_TECNICA.md, seção 6.1).
PERMITIR_MULTIPLAS_EMPRESAS_PATH = app_paths.DADOS_DIR / "config_permitir_multiplas_empresas.txt"


def permitir_multiplas_empresas_no_lote() -> bool:
    """Se True, `/identificar-pedidos` aceita um lote com arquivos de mais
    de uma empresa (raiz de CNPJ diferente) em vez de recusar — decisão do
    usuário, configurável em /cadastro ("Permitir misturar empresas
    diferentes no mesmo lote"). Por padrão (arquivo ausente ou não "true"),
    continua bloqueando: vendedor e condição de pagamento são escolhidos
    uma vez para o lote inteiro, então misturar empresas sem querer não
    tem uma resposta correta única para "qual cliente" — ligar essa opção
    é uma escolha consciente de quem está testando/usando o sistema.
    """
    if not PERMITIR_MULTIPLAS_EMPRESAS_PATH.exists():
        return False
    return PERMITIR_MULTIPLAS_EMPRESAS_PATH.read_text(encoding="utf-8").strip().lower() == "true"


def definir_permitir_multiplas_empresas_no_lote(valor: bool) -> None:
    """Grava a escolha do usuário. Chamado pela rota
    POST /api/configuracoes/permitir-multiplas-empresas.
    """
    PERMITIR_MULTIPLAS_EMPRESAS_PATH.write_text("true" if valor else "false", encoding="utf-8")


# Servidor central de correções (embalagem + de/para de código do
# cliente) — ver servidor_correcoes_cliente.py e a seção "Servidor de
# correções" em /config. Por enquanto só o administrador escreve ali;
# as outras máquinas só sincronizam (puxam) os dados de lá.
SERVIDOR_CORRECOES_URL_PATH = app_paths.DADOS_DIR / "config_servidor_correcoes_url.txt"
SERVIDOR_CORRECOES_TOKEN_PATH = app_paths.DADOS_DIR / "config_servidor_correcoes_token.txt"
SERVIDOR_CORRECOES_RESPONSAVEL_PATH = app_paths.DADOS_DIR / "config_servidor_correcoes_responsavel.txt"


def _ler_arquivo_config(caminho) -> str:
    if not caminho.exists():
        return ""
    return caminho.read_text(encoding="utf-8").strip()


def servidor_correcoes_url() -> str:
    return _ler_arquivo_config(SERVIDOR_CORRECOES_URL_PATH)


def servidor_correcoes_token() -> str:
    return _ler_arquivo_config(SERVIDOR_CORRECOES_TOKEN_PATH)


def servidor_correcoes_responsavel() -> str:
    return _ler_arquivo_config(SERVIDOR_CORRECOES_RESPONSAVEL_PATH)


def servidor_correcoes_configurado() -> bool:
    """True quando há URL e token suficientes pra tentar falar com o
    servidor central — usado tanto pra decidir se o botão "Sincronizar
    correções" fica habilitado quanto pra decidir, ao salvar uma
    correção/de-para em Embalagens, se tenta publicar no servidor central
    (ver web_app.py) ou só grava local (comportamento de antes dessa
    funcionalidade existir, preservado pra quem ainda não configurou).
    """
    return bool(servidor_correcoes_url() and servidor_correcoes_token())


def definir_configuracao_servidor_correcoes(url: str, token: str, responsavel: str) -> None:
    """Grava as três configurações juntas — chamado pela rota
    POST /api/configuracoes/servidor-correcoes.
    """
    SERVIDOR_CORRECOES_URL_PATH.write_text((url or "").strip(), encoding="utf-8")
    SERVIDOR_CORRECOES_TOKEN_PATH.write_text((token or "").strip(), encoding="utf-8")
    SERVIDOR_CORRECOES_RESPONSAVEL_PATH.write_text((responsavel or "").strip(), encoding="utf-8")


# Trava de segurança da tela "Servidor de correções central" — depois que
# a URL/token são gravados pela primeira vez, a tela passa a exigir essa
# senha pra mostrar os valores salvos ou gravar um novo (ver
# POST /api/configuracoes/servidor-correcoes e
# POST /api/configuracoes/servidor-correcoes/desbloquear em web_app.py).
# Só protege a TELA — o restante do app (sincronizar, publicar correção)
# continua lendo a URL/token normalmente, direto dos arquivos acima,
# trava nenhuma dessas chamadas internas.
#
# Recuperação se a senha for esquecida: apagar este arquivo (na pasta de
# dados da instalação) remove a trava — mesma lógica de qualquer outro
# arquivo de configuração desta tela, sem um mecanismo de "esqueci minha
# senha" à parte.
SERVIDOR_CORRECOES_SENHA_HASH_PATH = app_paths.DADOS_DIR / "config_servidor_correcoes_senha_hash.txt"


def servidor_correcoes_travado() -> bool:
    return SERVIDOR_CORRECOES_SENHA_HASH_PATH.exists()


def definir_senha_servidor_correcoes(senha: str) -> None:
    """Define (ou troca) a senha de segurança, travando a tela a partir de
    agora. Levanta ValueError se vazia — nunca trava com senha em branco
    (ninguém conseguiria destravar depois).
    """
    senha = (senha or "").strip()
    if not senha:
        raise ValueError("Informe uma senha de segurança.")
    SERVIDOR_CORRECOES_SENHA_HASH_PATH.write_text(generate_password_hash(senha), encoding="utf-8")


def verificar_senha_servidor_correcoes(senha: str) -> bool:
    """True só se a tela estiver travada E a senha informada bater com a
    salva. Chamado antes de mostrar os valores salvos ou de gravar um novo
    valor, enquanto travado.
    """
    if not servidor_correcoes_travado():
        return False
    hash_salvo = SERVIDOR_CORRECOES_SENHA_HASH_PATH.read_text(encoding="utf-8").strip()
    return check_password_hash(hash_salvo, senha or "")
