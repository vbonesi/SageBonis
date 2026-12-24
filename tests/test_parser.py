# -*- coding: utf-8 -*-
"""Parser de .dat (lógica pura, sem LibreOffice): chama parse_dat_file com arquivos escritos
numa pasta temporária.

Cobre também as regressões dos achados já corrigidos:
  - #4: entidade com dígito em bloco comentado (';E2M') tem que virar bloco
        comentado, não comentário solto (que seria perdido).
  - #5: .dat gravado em utf-8 tem que importar sem mojibake (utf-8 é tentado
        antes do latin-1).
"""
import pytest


@pytest.fixture
def parsear(mod, tmp_path):
    """parsear(nome, texto, entidades) -> {entidade: [linhas]}."""
    def _parsear(nome, texto, entidades_validas, encoding="latin-1"):
        caminho = tmp_path / nome
        caminho.write_bytes(texto.encode(encoding))
        all_data = {}
        mod.parse_dat_file(str(caminho), nome, all_data, entidades_validas)
        return all_data
    return _parsear


def test_bloco_ativo(mod, parsear):
    dados = parsear("pds.dat",
                    ";Comentario do ponto\n"
                    "PDS\n"
                    "\tID = P1\n"
                    "\tNOME = Posição Testé\n", {"PDS", "PDF", "E2M"})
    pds = dados["pds"]
    assert len(pds) == 1
    assert pds[0]["type"] == mod.CODIGO_BLOCO_ATIVO
    # acento em Latin-1 sem mojibake
    assert pds[0]["attributes"] == {"ID": "P1", "NOME": "Posição Testé"}
    # o comentário anterior vira comentário do bloco
    assert pds[0]["comment"] == "Comentario do ponto"


def test_bloco_comentado_com_digito_no_nome(mod, parsear):
    """#4: ';E2M' vira bloco comentado, não comentário solto."""
    dados = parsear("e2m.dat",
                    ";E2M\n"
                    ";\tID = E1\n"
                    ";\tNOME = Comentado\n", {"E2M", "GR2ACT", "PDS"})
    e2m = dados["e2m"]
    assert [linha["type"] for linha in e2m] == [mod.CODIGO_BLOCO_COMENTADO]
    assert e2m[0]["attributes"] == {"ID": "E1", "NOME": "Comentado"}


def test_bloco_comentado_com_digito_no_meio_do_nome(parsear):
    """#4: ';GR2ACT' também vira bloco."""
    assert len(parsear("gr2act.dat", ";GR2ACT\n;\tID = G1\n", {"GR2ACT"})["gr2act"]) == 1


def test_entidade_desconhecida_comentada_e_comentario(parsear):
    """#4: ';NAOEHENTIDADE' não cria entidade nova."""
    dados = parsear("pdf.dat", "PDF\n\tID = F0\n;NAOEHENTIDADE\n", {"PDF"})
    assert list(dados) == ["pdf"]


@pytest.mark.parametrize("encoding", ["utf-8", "latin-1"])
def test_encoding_sem_mojibake(parsear, encoding):
    """#5: utf-8 é tentado antes, sem quebrar o Latin-1, que é o formato nativo do SAGE."""
    dados = parsear("pdf.dat", "PDF\n\tID = F1\n\tNOME = Tensão média\n", {"PDF"}, encoding=encoding)
    assert dados["pdf"][0]["attributes"]["NOME"] == "Tensão média"


def test_crlf(parsear):
    """Arquivo editado no Windows: nenhum '\\r' sobra nos valores."""
    pas = parsear("pas.dat", "PAS\r\n\tID = A1\r\n\tNOME = Com CRLF\r\n", {"PAS"})["pas"]
    assert len(pas) == 1
    assert pas[0]["attributes"] == {"ID": "A1", "NOME": "Com CRLF"}


def test_includes_ativo_e_comentado(mod, parsear):
    cnf = parsear("cnf.dat", "#include sub/ativo.dat\n;#include sub/inativo.dat\n", {"CNF"})["cnf"]
    assert [(linha["type"], linha["data"]) for linha in cnf] == [
        (mod.CODIGO_INCLUDE, "sub/ativo.dat"),
        (mod.CODIGO_INCLUDE_COMENTADO, "sub/inativo.dat")]
    # toda linha carrega o caminho relativo, que a exportação usa
    assert [linha["origem"] for linha in cnf] == ["cnf.dat", "cnf.dat"]


def test_comentarios_soltos_fora_de_bloco(mod, parsear):
    """#4, 2ª parte: comentário antes de include e no fim do arquivo não some."""
    linhas = parsear("tdd.dat",
                     ";Cabecalho do arquivo\n"
                     ";gerado em 01/01\n"
                     "#include sub/a.dat\n"
                     ";rodape solto\n", {"TDD"})["tdd"]
    assert [linha["type"] for linha in linhas] == [
        mod.CODIGO_COMENTARIO_SIMPLES, mod.CODIGO_COMENTARIO_SIMPLES,
        mod.CODIGO_INCLUDE, mod.CODIGO_COMENTARIO_SIMPLES]
    assert linhas[0]["data"] == "Cabecalho do arquivo"
    assert linhas[-1]["data"] == "rodape solto"


def test_arquivo_so_de_comentarios_nao_importa_vazio(parsear):
    assert len(parsear("tcl.dat", ";so comentario\n;nada mais\n", {"TCL"})["tcl"]) == 2
