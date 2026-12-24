# -*- coding: utf-8 -*-
"""Round-trip import/export via LibreOffice/UNO real: gera uma base .dat sintética
pequena (autocontida, sem depender de caminho externo), importa numa cópia descartável
do SageBonis.ods, exporta de volta e confere o resultado byte a byte.

É o guarda-corpo do que a ferramenta promete: o que entra tem que sair igual -- acento
em Latin-1, include ativo e comentado, bloco comentado, comentário do bloco, linhas
ignoradas (Gera=q e vazio), backup .bak na reexportação, e exportação parcial pela aba
ativa e pela lista da aba Geral.

Nasceu como teste de paridade entre as duas trilhas do projeto; depois que a variante
avançada virou ferramenta própria (19/09/2026), virou o teste de round-trip desta aqui.
Nunca escreve nos arquivos rastreados.
"""
import os
from types import SimpleNamespace

import pytest
from uno_harness import TesteUno

pytestmark = pytest.mark.uno


def escrever_dat(pasta, nome_arquivo, conteudo):
    with open(os.path.join(pasta, nome_arquivo), "w", encoding="latin-1") as f:
        f.write(conteudo)


def gerar_fixture(pasta):
    """Base .dat sintética mínima: 1 LSC + 1 CNF + PDS ativo/comentado,
    includes ativo/comentado (e acento, para testar Latin-1) + 2 PDF."""
    escrever_dat(pasta, "lsc.dat", """
LSC
   ID= TESTE1
 NOME= Canal de teste
  GSD= TST
  MAP= GERAL
NSRV1= localhost
NSRV2= localhost
  TCV= CNVM
 TIPO= AA
  TTP= CX104

""")
    escrever_dat(pasta, "cnf.dat", """
CNF
    ID= TESTE1
   LSC= TESTE1
CONFIG= PlPr= 1 LiPr= 1 PlRe= 0 LiRe= 0

""")
    escrever_dat(pasta, "pds.dat", """#include sub/ativo.dat
;#include sub/inativo.dat

; comentário preservado no bloco ativo
PDS
   ID= TESTE:DJ:POSICAO
 NOME= Disjuntor Posição Testé
  TAC= TESTE1

PDS
   ID= TESTE:SC:POSICAO
 NOME= Seccionadora Posicao
  TAC= TESTE1

;PDS
;   ID= TESTE:DJ:RESERVA
; NOME= Disjuntor reserva
;  TAC= TESTE1

""")
    escrever_dat(pasta, "pdf.dat", """
PDF
    ID= TESTE_IED.CTRL-XCBR1$ST$Pos
   PNT= TESTE:DJ:POSICAO
 TPPNT= PDS
 KCONV= DPS0

PDF
    ID= TESTE_IED.CTRL-XCBR2$ST$Pos
   PNT= TESTE:SC:POSICAO
 TPPNT= PDS
 KCONV= DPS0

""")


@pytest.fixture(scope="module")
def cenario(tmp_path_factory):
    """Uma sessão do LibreOffice com todos os passos; os testes só conferem o que ela deixou."""
    entrada = str(tmp_path_factory.mktemp("entrada"))
    gerar_fixture(entrada)
    s = SimpleNamespace(**{nome: tmp_path_factory.mktemp(nome)
                           for nome in ("saida", "parcial", "lista", "vazia", "longa")})
    with TesteUno(porta=2200) as t:
        # Importação REPLACE reaproveita a aba existente em vez de removê-la e criar
        # outra: se algo falhar no meio, a planilha não fica sem ela.
        abas_antes = {t.doc.Sheets.getByIndex(i).Name for i in range(t.doc.Sheets.getCount())}
        t.definir_celula("Geral", 0, 3, entrada)  # A4
        t.chamar_macro("importar_dats")
        s.status_import = t.ler_celula("Geral", 1, 3)  # B4
        s.sumidas = sorted(abas_antes - {t.doc.Sheets.getByIndex(i).Name
                                       for i in range(t.doc.Sheets.getCount())})

        # Exercita codigos que nao surgem naturalmente do parser de .dat.
        linha = t.proxima_linha_livre("PDS")
        t.escrever_linha("PDS", linha, {
            "Origem": "pds.dat", "Gera": "n",
            "Comentario/Include": "Comentário solto — emoji 😀",
        })
        t.escrever_linha("PDS", linha + 1, {
            "Origem": "pds.dat", "Gera": "q", "ID": "NAO_EXPORTAR_Q",
        })
        t.escrever_linha("PDS", linha + 2, {
            "Origem": "pds.dat", "Gera": "", "ID": "NAO_EXPORTAR_VAZIO",
        })

        t.definir_celula("Geral", 0, 6, str(s.saida))  # A7
        t.chamar_macro("exportar_dats")
        s.status_export = t.ler_celula("Geral", 1, 6)  # B7
        # Segunda exportacao do mesmo conteudo deve criar backups dos .dat.
        t.chamar_macro("exportar_dats")
        s.status_reexport = t.ler_celula("Geral", 1, 6)  # B7

        t.definir_celula("Geral", 0, 6, str(s.parcial))  # A7
        t.ativar_aba("PDS")
        t.chamar_macro("exportar_parcial")
        s.status_parcial = t.ler_celula("Geral", 1, 6)  # B7

        # Pela aba Geral, a coluna C a partir da linha 14 define a lista; nomes
        # inexistentes sao ignorados.
        t.ativar_aba("Geral")
        for linha_geral in range(13, 144):
            t.definir_celula("Geral", 2, linha_geral, "")
        t.definir_celula("Geral", 2, 13, "PDS")
        t.definir_celula("Geral", 2, 14, "PDF")
        t.definir_celula("Geral", 2, 15, "NAO_EXISTE")
        t.definir_celula("Geral", 0, 6, str(s.lista))
        t.chamar_macro("exportar_parcial")
        s.status_parcial_lista = t.ler_celula("Geral", 1, 6)

        for linha_geral in range(13, 144):
            t.definir_celula("Geral", 2, linha_geral, "")
        t.definir_celula("Geral", 0, 6, str(s.vazia))
        t.chamar_macro("exportar_parcial")
        s.status_parcial_vazia = t.ler_celula("Geral", 1, 6)

        # Lista longa: a entidade fica na linha 201, bem depois do antigo limite fixo
        # de 130 linhas (C14:C144), que ignorava em silencio tudo dali pra baixo
        # (auditoria #12). Fica por ultimo de proposito: celula escrita fora da area
        # usada original do .ods nao volta a ficar vazia por setString("") neste
        # LibreOffice, entao ela contaminaria os cenarios seguintes.
        t.definir_celula("Geral", 2, 200, "PDF")
        t.definir_celula("Geral", 0, 6, str(s.longa))
        t.chamar_macro("exportar_parcial")
        s.status_parcial_longa = t.ler_celula("Geral", 1, 6)
    s.pds_bytes = (s.saida / "pds.dat").read_bytes()
    s.pds_texto = s.pds_bytes.decode("latin-1")
    return s


@pytest.mark.parametrize("etapa", ["import", "export", "reexport", "parcial", "parcial_lista",
                                   "parcial_longa"])
def test_status_sem_erro(cenario, etapa):
    assert "ERRO" not in getattr(cenario, "status_" + etapa).upper()


def test_importacao_nao_faz_aba_sumir(cenario):
    assert cenario.sumidas == []


def test_exporta_os_dat_esperados(cenario):
    assert sorted(n for n in os.listdir(cenario.saida) if n.endswith(".dat")) == [
        "cnf.dat", "lsc.dat", "pdf.dat", "pds.dat"]


@pytest.mark.parametrize("trecho", [
    "#include sub/ativo.dat",
    ";#include sub/inativo.dat",
    ";PDS",
    ";\tID = TESTE:DJ:RESERVA",
    ";comentário preservado no bloco ativo",
    ";Comentário solto - emoji ?",  # travessão e emoji não existem em Latin-1
])
def test_trecho_preservado(cenario, trecho):
    assert trecho in cenario.pds_texto


def test_acento_sai_em_latin1(cenario):
    assert "Posição Testé".encode("latin-1") in cenario.pds_bytes
    assert "Posição Testé".encode("utf-8") not in cenario.pds_bytes


@pytest.mark.parametrize("identificador", ["NAO_EXPORTAR_Q", "NAO_EXPORTAR_VAZIO"])
def test_linha_ignorada_nao_e_exportada(cenario, identificador):
    assert identificador not in cenario.pds_texto


def test_reexportacao_cria_bak_com_o_conteudo_anterior(cenario):
    assert (cenario.saida / "pds.dat.bak").read_bytes() == cenario.pds_bytes


def test_parcial_pela_aba_ativa(cenario):
    assert os.listdir(cenario.parcial) == ["pds.dat"]
    assert (cenario.parcial / "pds.dat").read_bytes() == cenario.pds_bytes


def test_parcial_por_lista_grava_so_as_entidades_com_aba(cenario):
    assert sorted(os.listdir(cenario.lista)) == ["pdf.dat", "pds.dat"]


def test_parcial_por_lista_le_alem_da_linha_144(cenario):
    assert os.listdir(cenario.longa) == ["pdf.dat"]


def test_parcial_por_lista_vazia_avisa_e_nao_grava(cenario):
    assert "AVISO" in cenario.status_parcial_vazia.upper()
    assert os.listdir(cenario.vazia) == []
