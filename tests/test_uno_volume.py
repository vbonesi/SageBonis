# -*- coding: utf-8 -*-
"""Teste de volume via LibreOffice/UNO real: gera uma base .dat sintética de ~50 mil
blocos (PDS, PDF e CNF, com acento Latin-1, includes e blocos comentados), importa numa
cópia descartável do SageBonis.ods, exporta de volta e confere contagem e conteúdo.

Mede o tempo de importação e de exportação e reprova se passar do limite (≈3× o medido
em 01/12/2026): a ideia é pegar regressão de desempenho (algo
quadrático), não cravar um tempo absoluto. Nunca escreve nos arquivos rastreados.
"""
import os
import time
from types import SimpleNamespace

import pytest
from uno_harness import TesteUno

pytestmark = pytest.mark.uno

# Blocos por entidade e por arquivo; cada 10º bloco é comentado.
BLOCOS = {"PDS": 20000, "PDF": 20000, "CNF": 10000}
POR_ARQUIVO = 5000
# Limites em segundos (≈3× o medido em 01/12/2026; a importação ficou mais rápida depois, e o
# limite foi mantido com folga por causa da CI). Ajustar junto com o README se o hardware mudar.
LIMITE_IMPORTACAO_S = 30
LIMITE_EXPORTACAO_S = 3


def bloco(ent, i):
    if ent == "PDS":
        corpo = f"   ID= VOL:PDS:{i:06d}\n NOME= Ponto de volume {i} Posição\n  TAC= VOL1\n"
    elif ent == "PDF":
        corpo = (f"    ID= VOL_IED.CTRL-{i:06d}$ST$Pos\n   PNT= VOL:PDS:{i:06d}\n"
                 f" TPPNT= PDS\n KCONV= DPS0\n")
    else:
        corpo = f"    ID= VOL{i:06d}\n   LSC= VOL1\nCONFIG= PlPr= 1 LiPr= 1 PlRe= 0 LiRe= 0\n"
    if i % 10 == 0:
        return "".join(";" + (linha if linha.strip() else "") + "\n" for linha in (ent + "\n" + corpo).splitlines()) + "\n"
    return f"{ent}\n{corpo}\n"


def gerar_base(pasta):
    total = 0
    for ent, n in BLOCOS.items():
        arquivos = []
        for k, ini in enumerate(range(0, n, POR_ARQUIVO)):
            nome = f"{ent.lower()}_{k}.dat"
            arquivos.append(nome)
            with open(os.path.join(pasta, nome), "w", encoding="latin-1") as f:
                for i in range(ini, min(ini + POR_ARQUIVO, n)):
                    f.write(bloco(ent, i))
                    total += 1
        # arquivo principal da entidade só com includes
        with open(os.path.join(pasta, f"{ent.lower()}.dat"), "w", encoding="latin-1") as f:
            for nome in arquivos:
                f.write(f"#include {nome}\n")
            f.write(";#include inativo.dat\n")
    return total


@pytest.fixture(scope="module")
def volume(tmp_path_factory):
    entrada, saida = tmp_path_factory.mktemp("entrada"), tmp_path_factory.mktemp("saida")
    gerar_base(str(entrada))
    s = SimpleNamespace(saida=saida)
    with TesteUno(porta=2300) as t:
        t.definir_celula("Geral", 0, 3, str(entrada))
        t0 = time.time()
        t.chamar_macro("importar_dats")
        s.t_importacao = time.time() - t0
        s.status_importacao = t.ler_celula("Geral", 1, 3)
        s.linhas = {e: t.contar_linhas(e) for e in BLOCOS}

        t.definir_celula("Geral", 0, 6, str(saida))
        t0 = time.time()
        t.chamar_macro("exportar_dats")
        s.t_exportacao = time.time() - t0
        s.status_exportacao = t.ler_celula("Geral", 1, 6)
    print(f"Importação: {s.t_importacao:.1f}s (limite {LIMITE_IMPORTACAO_S}s)")
    print(f"Exportação: {s.t_exportacao:.1f}s (limite {LIMITE_EXPORTACAO_S}s)")
    return s


def test_status_sem_erro(volume):
    assert "ERRO" not in volume.status_importacao.upper()
    assert "ERRO" not in volume.status_exportacao.upper()


@pytest.mark.parametrize("entidade", list(BLOCOS))
def test_todas_as_linhas_importadas(volume, entidade):
    assert volume.linhas[entidade] >= BLOCOS[entidade]


def test_importacao_dentro_do_limite(volume):
    assert volume.t_importacao <= LIMITE_IMPORTACAO_S


def test_exportacao_dentro_do_limite(volume):
    assert volume.t_exportacao <= LIMITE_EXPORTACAO_S


def test_pds_exportado_inteiro(volume):
    """A exportação preserva a estrutura: os blocos ficam nos pds_N.dat."""
    partes = sorted(volume.saida.glob("pds_*"))
    assert len(partes) == 4
    dados = b"".join(p.read_bytes() for p in partes)
    # contagens fora do assert: numa falha, o pytest imprimiria os megabytes do texto
    blocos, comentados = dados.count(b"VOL:PDS:"), dados.count(b";PDS")
    em_latin1, em_utf8 = "Posição".encode("latin-1") in dados, "Posição".encode("utf-8") in dados
    assert blocos >= BLOCOS["PDS"]
    assert comentados == BLOCOS["PDS"] // 10
    assert em_latin1
    assert not em_utf8


def test_arquivo_principal_so_com_includes(volume):
    principal = (volume.saida / "pds.dat").read_bytes().decode("latin-1")
    assert "#include pds_0.dat" in principal
    assert ";#include inativo.dat" in principal
