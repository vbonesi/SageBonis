# -*- coding: utf-8 -*-
"""EXPORTAÇÃO (lógica pura, sem LibreOffice): os defeitos do parecer técnico
de 21/12/2026, cada um reproduzido antes da correção.

  A1. Quebra de linha num valor de atributo (Alt+Enter ou texto colado) saía como uma linha
      nova: num bloco comentado ('c'), a continuação ficava SEM ';' e o carregador do SAGE a
      lia como atributo do registro ATIVO anterior do arquivo.
  A2. Uma Origem '../fora.dat' (ou caminho absoluto) gravava fora da pasta de destino.
  A3. O .bak guardava uma geração só: a segunda exportação apagava o original.
  B5. Código desconhecido na coluna Gera ('X1', 'y') sumia da exportação sem contagem.

E um defeito achado depois, na revisão da documentação (22/12/2026):

  P1. Na exportação parcial pela lista da aba Geral, um nome sem aba correspondente era
      pulado sem aviso.

A régua é a gramática do carregador (tests/gramatica_sage.py).
"""
import os

import pytest
from gramatica_sage import ler_latin1, registros_do_carregador
from planilha_falsa import DocFalso, FolhaFalsa

CABECALHO = ["Origem", "Gera", "Comentario/Include", "ID", "NOME", "TIPO"]


def aba(nome, *linhas):
    return FolhaFalsa(nome, [list(CABECALHO)] + [list(linha) for linha in linhas])


def aba_versao(versao, origem="pds.dat"):
    """Aba PDS com um bloco só, de ID = versao."""
    return aba("pds", [origem, "x", "", versao, "", ""])


def arquivos(pasta):
    """Caminhos completos de todos os arquivos da pasta."""
    return [os.path.join(r, f) for r, _, fs in os.walk(pasta) for f in fs]


# ===== A1: quebra de linha em valor ==================================================
@pytest.fixture
def com_quebras(mod, tmp_path):
    pds = aba("pds",
              ["pds.dat", "x", "", "P0", "Ativo anterior", "ANTIGO"],
              ["pds.dat", "c", "", "P1", "linha1\nTIPO = ATIVADO", ""],
              ["pds.dat", "x", "obs 1\nobs 2", "P2", "nome\r\ncom quebra", "X"],
              ["pds.dat", "n", "comentário\nem duas linhas", "", "", ""],
              ["inc.dat", "i", "A/pds.dat\n", "", "", ""])
    resultado = mod._exportar_folhas([pds], str(tmp_path))
    assert not resultado.erros
    return resultado, ler_latin1(tmp_path / "pds.dat")


def test_a1_registros_vistos_pelo_carregador(com_quebras):
    """Só os dois ativos: P0 não ganha atributo do bloco comentado e a quebra em P2 vira espaço."""
    _, texto = com_quebras
    assert registros_do_carregador(texto) == [
        ("PDS", (("ID", "P0"), ("NOME", "Ativo anterior"), ("TIPO", "ANTIGO"))),
        ("PDS", (("ID", "P2"), ("NOME", "nome com quebra"), ("TIPO", "X")))]


def test_a1_bloco_comentado_e_comentario_saem_todos_com_ponto_e_virgula(com_quebras):
    _, texto = com_quebras
    bloco_comentado = texto.split("\n\n")[1].splitlines()
    assert [linha for linha in bloco_comentado if not linha.startswith(";")] == []
    assert ";comentário\n;em duas linhas" in texto


def test_a1_include_com_quebra_sai_numa_linha_so(com_quebras, tmp_path):
    assert ler_latin1(tmp_path / "inc.dat") == "#include A/pds.dat\n"


def test_a1_quebras_vao_para_o_status(com_quebras):
    resultado, _ = com_quebras
    assert resultado.quebras_de_linha == 3  # bloco c, bloco x, include
    assert "quebra de linha" in resultado.avisos()


def test_a1_quebra_no_cabecalho(mod, tmp_path):
    folha = FolhaFalsa("pds", [["Origem", "Gera", "Comentario/Include", "ID\nX"],
                               ["h.dat", "x", "", "P9"]])
    resultado = mod._exportar_folhas([folha], str(tmp_path))
    assert "\tID X = P9" in ler_latin1(tmp_path / "h.dat")
    assert resultado.quebras_de_linha == 1


# ===== A2: Origem fora da pasta de destino ===========================================
def test_a2_origem_fora_da_pasta_e_recusada(mod, tmp_path):
    destino = tmp_path / "a2" / "saida"
    destino.mkdir(parents=True)
    pds = aba("pds",
              ["../fora.dat", "x", "", "P1", "a", ""],
              ["sub/../../fora2.dat", "x", "", "P2", "b", ""],
              [str(tmp_path / "absoluto.dat"), "x", "", "P3", "c", ""],
              ["C:/Windows/pds.dat", "x", "", "P4", "d", ""],
              ["ok/pds.dat", "x", "", "P5", "e", ""])
    resultado = mod._exportar_folhas([pds], str(destino))
    # em toda a árvore, só a Origem válida foi gravada
    assert arquivos(tmp_path) == [str(destino / "ok" / "pds.dat")]
    assert len(resultado.erros) == 4


def test_a2_temporario_nao_segue_link_simbolico(mod, tmp_path):
    destino = tmp_path / "saida"
    destino.mkdir()
    fora = tmp_path / "fora.txt"
    fora.write_text("INTOCADO", encoding="latin-1")
    (destino / "pds.dat.tmp").symlink_to(fora)
    resultado = mod._exportar_folhas([aba_versao("V1")], str(destino))
    assert not resultado.erros
    assert ler_latin1(fora) == "INTOCADO"
    saida = destino / "pds.dat"
    assert not saida.is_symlink()
    assert "ID = V1" in ler_latin1(saida)


# ===== A3: .bak de várias gerações ===================================================
def test_a3_original_sobrevive_a_tres_exportacoes(mod, tmp_path):
    (tmp_path / "pds.dat").write_text("PDS\n\tID = ORIGINAL\n", encoding="latin-1")
    for versao in ("V1", "V2", "V3"):
        mod._exportar_folhas([aba_versao(versao)], str(tmp_path))
    assert any("ID = ORIGINAL" in ler_latin1(f) for f in arquivos(tmp_path))
    assert "ID = V2" in ler_latin1(tmp_path / "pds.dat.bak")
    assert "ID = V3" in ler_latin1(tmp_path / "pds.dat")
    assert [f for f in arquivos(tmp_path) if f.endswith(".tmp")] == []


def test_a3_bak_anterior_vai_para_a_pasta_de_backup(mod, tmp_path):
    for versao in ("V1", "V2", "V3"):
        resultado = mod._exportar_folhas([aba_versao(versao)], str(tmp_path))
    rotacionados = [f for f in arquivos(tmp_path)
                    if os.path.basename(os.path.dirname(f)).startswith("backup_")]
    assert len(rotacionados) == 1
    assert "ID = V1" in ler_latin1(rotacionados[0])
    assert resultado.backups_rotacionados == 1
    assert "backup_" in resultado.avisos()


def test_a3_destino_por_link_simbolico(mod, tmp_path):
    """A rotação usa o caminho real: o .bak antigo cai em backup_*/<origem>.bak."""
    real = tmp_path / "real" / "base"
    real.mkdir(parents=True)
    atalho = tmp_path / "atalho"
    atalho.symlink_to(real)
    for versao in ("V1", "V2", "V3"):
        resultado = mod._exportar_folhas([aba_versao(versao, "sub/pds.dat")], str(atalho))
    assert not resultado.erros
    rotacionados = [os.path.relpath(f, real) for f in arquivos(tmp_path / "real")
                    if f.endswith(".bak") and f != str(real / "sub" / "pds.dat.bak")]
    assert rotacionados
    for caminho in rotacionados:
        pasta, *resto = caminho.split(os.sep)
        assert pasta.startswith("backup_")
        assert resto == ["sub", "pds.dat.bak"]


def test_a3_exportacoes_no_mesmo_segundo(mod, tmp_path, monkeypatch):
    """Cada rotação tem a sua pasta: nenhuma geração é sobrescrita."""
    with monkeypatch.context() as m:
        m.setattr(mod.time, "strftime", lambda *_: "20260101-000000")
        for versao in ("V1", "V2", "V3", "V4"):
            mod._exportar_folhas([aba_versao(versao)], str(tmp_path))
    conteudos = "".join(ler_latin1(f) for f in arquivos(tmp_path))
    assert [v for v in ("V1", "V2", "V3", "V4") if "ID = " + v not in conteudos] == []


def test_a3_mantem_a_permissao_do_arquivo_anterior(mod, tmp_path):
    saida = tmp_path / "pds.dat"
    mod._exportar_folhas([aba_versao("V1")], str(tmp_path))
    saida.chmod(0o640)
    mod._exportar_folhas([aba_versao("V2")], str(tmp_path))
    assert saida.stat().st_mode & 0o777 == 0o640


# ===== B5: código desconhecido na coluna Gera ========================================
def test_b5_codigo_desconhecido_e_contado(mod, tmp_path):
    resultado = mod._exportar_folhas([aba("pds",
                                          ["pds.dat", "X1", "", "P1", "", ""],
                                          ["pds.dat", "y", "", "P2", "", ""],
                                          ["pds.dat", " X ", "", "P3", "", ""],
                                          ["pds.dat", "q", "", "P4", "", ""])], str(tmp_path))
    assert resultado.codigos_desconhecidos == 2
    assert "código desconhecido" in resultado.avisos()
    # ' X ' (com espaço e maiúscula) continua valendo como 'x'
    assert ("PDS", (("ID", "P3"),)) in registros_do_carregador(ler_latin1(tmp_path / "pds.dat"))


# ===== P1: entidade da lista da Geral sem aba ========================================
def test_p1_entidade_da_lista_sem_aba(mod):
    doc = DocFalso(aba("Geral"), aba("PDS"), aba("pdf"))
    abas, sem_aba = mod._abas_da_lista(doc, ["pds", "pdf", "pdx", "cnf"])
    assert [a.getName() for a in abas] == ["PDS", "pdf"]  # sem diferenciar maiúsculas
    assert sem_aba == ["pdx", "cnf"]  # na ordem da lista
    resultado = mod.ResultadoExportacao()
    resultado.entidades_sem_aba = sem_aba
    assert "2 entidade(s) da lista sem aba" in resultado.avisos()
    assert "pdx, cnf" in resultado.avisos()


def test_p1_sem_nome_faltando_nao_ha_aviso(mod):
    assert mod.ResultadoExportacao().avisos() == ""
