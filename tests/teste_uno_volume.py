# -*- coding: utf-8 -*-
"""Teste de volume via LibreOffice/UNO real: gera uma base .dat sintética de ~50 mil
blocos (PDS, PDF e CNF, com acento Latin-1, includes e blocos comentados), importa numa
cópia descartável do SageBonis.ods, exporta de volta e confere contagem e conteúdo.

Mede o tempo de importação e de exportação e reprova se passar do limite (≈3× o medido
em 01/12/2026, ver Roadmap do README): a ideia é pegar regressão de desempenho (algo
quadrático), não cravar um tempo absoluto. Nunca escreve nos arquivos rastreados.

Requer 'soffice' no PATH (ou SAGEBONIS_SOFFICE). Roda com:
    python tests/teste_uno_volume.py
"""
import os
import shutil
import sys
import tempfile
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from uno_harness import TesteUno  # noqa: E402

_RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ODS = os.path.join(_RAIZ, "SageBonis.ods")
PY = os.path.join(_RAIZ, "ImportadorSAGE.py")

# Blocos por entidade e por arquivo; cada 10º bloco é comentado.
BLOCOS = {"PDS": 20000, "PDF": 20000, "CNF": 10000}
POR_ARQUIVO = 5000
# Limites em segundos (≈3× o medido em 01/12/2026; a importação ficou mais rápida depois, e o
# limite foi mantido com folga por causa da CI). Ajustar junto com o README se o hardware mudar.
LIMITE_IMPORTACAO_S = 30
LIMITE_EXPORTACAO_S = 3

falhas = []


def check(nome, cond):
    print(f"[{'OK' if cond else 'FALHOU'}] {nome}")
    if not cond:
        falhas.append(nome)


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


pasta_in = tempfile.mkdtemp(prefix="sagebonis_vol_in_")
pasta_out = tempfile.mkdtemp(prefix="sagebonis_vol_out_")
try:
    total = gerar_base(pasta_in)
    print(f"Base sintética: {total} blocos em {len(os.listdir(pasta_in))} arquivos")
    with TesteUno(porta=2300, ods_origem=ODS, py_origem=PY) as t:
        t.definir_celula("Geral", 0, 3, pasta_in)
        t0 = time.time()
        t.chamar_macro("importar_dats")
        t_imp = time.time() - t0
        status_imp = t.ler_celula("Geral", 1, 3)
        linhas = {e: t.contar_linhas(e) for e in BLOCOS}

        t.definir_celula("Geral", 0, 6, pasta_out)
        t0 = time.time()
        t.chamar_macro("exportar_dats")
        t_exp = time.time() - t0
        status_exp = t.ler_celula("Geral", 1, 6)

    print(f"Importação: {t_imp:.1f}s (limite {LIMITE_IMPORTACAO_S}s)")
    print(f"Exportação: {t_exp:.1f}s (limite {LIMITE_EXPORTACAO_S}s)")
    check("importação sem erro", "ERRO" not in status_imp.upper())
    check("exportação sem erro", "ERRO" not in status_exp.upper())
    for ent, n in BLOCOS.items():
        check(f"{ent}: {n} linhas importadas (veio {linhas[ent]})", linhas[ent] >= n)
    check(f"importação dentro do limite ({t_imp:.1f}s)", t_imp <= LIMITE_IMPORTACAO_S)
    check(f"exportação dentro do limite ({t_exp:.1f}s)", t_exp <= LIMITE_EXPORTACAO_S)

    # A exportação preserva a estrutura: pds.dat só traz os includes; os blocos ficam
    # nos pds_N.dat.
    partes = sorted(n for n in os.listdir(pasta_out) if n.startswith("pds_"))
    check(f"exportou os 4 arquivos de PDS ({partes})", len(partes) == 4)
    dados = b""
    for n in partes:
        with open(os.path.join(pasta_out, n), "rb") as f:
            dados += f.read()
    texto = dados.decode("latin-1")
    check("PDS exportado: todos os blocos presentes",
          texto.count("VOL:PDS:") >= BLOCOS["PDS"])
    check("PDS exportado: acento em Latin-1", "Posição".encode("latin-1") in dados
          and "Posição".encode("utf-8") not in dados)
    check("PDS exportado: blocos comentados preservados", texto.count(";PDS") == BLOCOS["PDS"] // 10)
    with open(os.path.join(pasta_out, "pds.dat"), "rb") as f:
        principal = f.read().decode("latin-1")
    check("pds.dat: includes ativo e comentado preservados",
          "#include pds_0.dat" in principal and ";#include inativo.dat" in principal)
finally:
    shutil.rmtree(pasta_in, ignore_errors=True)
    shutil.rmtree(pasta_out, ignore_errors=True)

print()
if falhas:
    print(f"{len(falhas)} checagem(ns) FALHOU/FALHARAM: {falhas}")
    sys.exit(1)
print("Teste de volume passou.")
