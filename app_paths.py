"""Onde a aplicação guarda dados persistentes do usuário (cadastro de
produtos, configurações, logs) — centralizado aqui pra não duplicar a
lógica de "onde fica isso" em cada módulo (produtos_db.py, app_config.py,
salesforce/config.py, salesforce/queries.py, logging_config.py, web_app.py
— todos usavam, cada um por conta própria, a mesma checagem
`getattr(sys, "frozen", False)` pra decidir isso).

Em modo desenvolvimento (`python web_app.py`), os dados continuam na raiz
do projeto, como sempre.

No executável empacotado (PyInstaller), os dados NÃO ficam mais ao lado
do `.exe`: cada nova versão compilada mora numa pasta nova
(`dist_v1.8.x\\ExportaPedido_v1.8.x\\...`), e se os dados do usuário
(cadastro de produtos, ID da extensão, consultas SOQL customizadas)
ficassem ali, cada atualização apagaria tudo e o usuário teria que
reconfigurar do zero a cada nova versão. Em vez disso, usamos uma pasta
fixa por usuário do Windows (`%LOCALAPPDATA%\\ExportaPedido`), que
nenhuma versão cria do zero nem substitui — só o `.exe` muda a cada
atualização, os dados continuam no mesmo lugar.
"""
import os
import shutil
import sys
from pathlib import Path

if getattr(sys, "frozen", False):
    DADOS_DIR = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "ExportaPedido"
else:
    DADOS_DIR = Path(__file__).resolve().parent

DADOS_DIR.mkdir(parents=True, exist_ok=True)

# Nomes dos arquivos de dados do esquema antigo (todos ficavam ao lado do
# .exe) — usados só pela migração automática abaixo, uma vez por
# instalação. Se um novo arquivo de dados for criado no futuro, adicione
# o nome aqui também para ele ser migrado automaticamente.
_ARQUIVOS_PARA_MIGRAR = [
    "produtos.db",
    "salesforce_extension_id.txt",
    "query_produtos_sincronizacao.txt",
    "query_clientes_sincronizacao.txt",
    "query_vendedores_sincronizacao.txt",
    "query_condicoes_pagamento_sincronizacao.txt",
    "config_permitir_multiplas_empresas.txt",
]


def _pasta_exe_atual() -> Path | None:
    if not getattr(sys, "frozen", False):
        return None
    return Path(sys.executable).resolve().parent


def _localizar_pasta_dados_antiga() -> Path | None:
    """Acha a pasta onde uma versão anterior a essa mudança guardava os
    dados do usuário (ao lado do próprio `.exe`), pra migrar
    automaticamente. Tenta, nessa ordem:

    1. a pasta do `.exe` ATUAL — cobre quem só troca o `.exe` dentro da
       mesma pasta, em vez de trocar a pasta inteira a cada versão;
    2. pastas irmãs da pasta do `.exe` atual (mesmo diretório pai) que
       tenham algum dos arquivos de dados — cobre o padrão real de
       distribuição deste projeto, onde cada versão mora numa pasta
       "ExportaPedido_vX.Y.Z" nova, tipicamente extraída ao lado das
       anteriores.

    Só migra automaticamente quando a busca é inequívoca — com mais de
    uma pasta irmã candidata, não há como saber qual é "a" versão
    anterior sem arriscar pegar a errada, então não migra nada (fica
    como uma instalação nova; o usuário precisaria copiar manualmente
    nesse caso raro).
    """
    pasta_atual = _pasta_exe_atual()
    if pasta_atual is None:
        return None

    if any((pasta_atual / nome).exists() for nome in _ARQUIVOS_PARA_MIGRAR):
        return pasta_atual

    candidatas = [
        irma
        for irma in pasta_atual.parent.iterdir()
        if irma.is_dir()
        and irma != pasta_atual
        and any((irma / nome).exists() for nome in _ARQUIVOS_PARA_MIGRAR)
    ]
    return candidatas[0] if len(candidatas) == 1 else None


def migrar_dados_antigos_se_necessario() -> None:
    """Copia os arquivos de dados do esquema antigo (ao lado do `.exe`)
    pra pasta fixa nova (`DADOS_DIR`), UMA VEZ — só quando a pasta nova
    ainda não tem aquele arquivo e uma pasta antiga inequívoca foi
    encontrada. Não faz nada em modo desenvolvimento, nem numa instalação
    nova sem dado nenhum pra migrar. Chamada automaticamente abaixo, ao
    importar este módulo — antes de qualquer outro módulo (produtos_db,
    app_config, salesforce/*) computar os próprios caminhos a partir de
    `DADOS_DIR`.
    """
    origem = _localizar_pasta_dados_antiga()
    if origem is None:
        return

    # Garante que a pasta de destino existe por conta própria (não
    # depende do `DADOS_DIR.mkdir(...)` lá embaixo neste módulo ter
    # rodado pra ESTE valor específico de `DADOS_DIR` — importa pra
    # testes, que trocam `DADOS_DIR` depois da importação).
    DADOS_DIR.mkdir(parents=True, exist_ok=True)

    for nome in _ARQUIVOS_PARA_MIGRAR:
        destino_arquivo = DADOS_DIR / nome
        origem_arquivo = origem / nome
        if destino_arquivo.exists() or not origem_arquivo.exists():
            continue
        shutil.copy2(origem_arquivo, destino_arquivo)


migrar_dados_antigos_se_necessario()
