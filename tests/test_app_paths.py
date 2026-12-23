import pytest

import app_paths


@pytest.fixture()
def simular_frozen(tmp_path, monkeypatch):
    """Simula o executável empacotado (PyInstaller): sys.frozen=True,
    sys.executable apontando pra dentro de uma pasta de instalação
    fictícia, e app_paths.DADOS_DIR redirecionado pra um local novo e
    isolado (nunca o %LOCALAPPDATA% de verdade).
    """
    import sys

    pasta_instalacao = tmp_path / "instalacao" / "ExportaPedido_v1.8.5"
    pasta_instalacao.mkdir(parents=True)
    exe = pasta_instalacao / "ExportaPedido_v1.8.5.exe"
    exe.write_bytes(b"")

    dados_novos = tmp_path / "dados_novos"

    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(exe))
    monkeypatch.setattr(app_paths, "DADOS_DIR", dados_novos)

    return pasta_instalacao, dados_novos


def test_pasta_exe_atual_none_quando_nao_frozen():
    assert app_paths._pasta_exe_atual() is None


def test_localizar_pasta_dados_antiga_none_quando_nao_frozen():
    assert app_paths._localizar_pasta_dados_antiga() is None


def test_migrar_dados_antigos_nao_faz_nada_quando_nao_frozen(tmp_path, monkeypatch):
    dados_novos = tmp_path / "dados_novos"
    monkeypatch.setattr(app_paths, "DADOS_DIR", dados_novos)

    app_paths.migrar_dados_antigos_se_necessario()

    assert not (dados_novos / "produtos.db").exists()


def test_migrar_dados_antigos_nao_faz_nada_sem_dado_nenhum_pra_migrar(simular_frozen):
    _pasta_instalacao, dados_novos = simular_frozen

    app_paths.migrar_dados_antigos_se_necessario()

    assert not (dados_novos / "produtos.db").exists()


def test_migrar_dados_antigos_da_propria_pasta_do_exe(simular_frozen):
    # Cobre quem só troca o .exe dentro da mesma pasta, sem trocar a
    # pasta inteira a cada versão.
    pasta_instalacao, dados_novos = simular_frozen
    (pasta_instalacao / "produtos.db").write_bytes(b"dados antigos")
    (pasta_instalacao / "salesforce_extension_id.txt").write_text("abc123")

    app_paths.migrar_dados_antigos_se_necessario()

    assert (dados_novos / "produtos.db").read_bytes() == b"dados antigos"
    assert (dados_novos / "salesforce_extension_id.txt").read_text() == "abc123"


def test_migrar_dados_antigos_de_pasta_irma_unica(simular_frozen):
    # Padrão real de distribuição: a versão nova mora numa pasta própria
    # (ExportaPedido_v1.8.5), e a versão anterior (com os dados) mora
    # numa pasta irmã (ExportaPedido_v1.8.4), extraída ao lado.
    pasta_instalacao, dados_novos = simular_frozen
    pasta_antiga = pasta_instalacao.parent / "ExportaPedido_v1.8.4"
    pasta_antiga.mkdir()
    (pasta_antiga / "produtos.db").write_bytes(b"dados da v1.8.4")

    app_paths.migrar_dados_antigos_se_necessario()

    assert (dados_novos / "produtos.db").read_bytes() == b"dados da v1.8.4"


def test_migrar_dados_antigos_nao_migra_com_duas_pastas_irmas_candidatas(simular_frozen):
    # Ambíguo (duas pastas irmãs com dados) — não arrisca migrar a errada.
    pasta_instalacao, dados_novos = simular_frozen
    pasta_antiga_1 = pasta_instalacao.parent / "ExportaPedido_v1.8.3"
    pasta_antiga_1.mkdir()
    (pasta_antiga_1 / "produtos.db").write_bytes(b"v1.8.3")
    pasta_antiga_2 = pasta_instalacao.parent / "ExportaPedido_v1.8.4"
    pasta_antiga_2.mkdir()
    (pasta_antiga_2 / "produtos.db").write_bytes(b"v1.8.4")

    app_paths.migrar_dados_antigos_se_necessario()

    assert not (dados_novos / "produtos.db").exists()


def test_migrar_dados_antigos_nao_sobrescreve_quando_ja_existe_na_pasta_nova(simular_frozen):
    pasta_instalacao, dados_novos = simular_frozen
    (pasta_instalacao / "produtos.db").write_bytes(b"dados antigos")
    dados_novos.mkdir(parents=True)
    (dados_novos / "produtos.db").write_bytes(b"dados ja migrados antes")

    app_paths.migrar_dados_antigos_se_necessario()

    assert (dados_novos / "produtos.db").read_bytes() == b"dados ja migrados antes"
