# -*- coding: utf-8 -*-
"""Consistência entre arquivos que precisam andar juntos (sem LibreOffice).

  * a versão da macro (`__version__` em ImportadorSAGE.py) é a mesma do cabeçalho da macro,
    do "Versão atual" do README e da última versão publicada no CHANGELOG.md;
  * AGENTS.md é cópia do CLAUDE.md (o mesmo contexto para agentes diferentes).

Roda com: python tests/smoke_test_consistencia.py
"""
import importlib.util
import os
import re

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

falhas = []


def check(nome, cond):
    print(f"[{'OK' if cond else 'FALHOU'}] {nome}")
    if not cond:
        falhas.append(nome)


def ler(nome):
    with open(os.path.join(RAIZ, nome), encoding="utf-8") as f:
        return f.read()


def main():
    spec = importlib.util.spec_from_file_location("mod_versao", os.path.join(RAIZ, "ImportadorSAGE.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    versao = mod.__version__
    check(f"__version__ tem o formato X.Y.Z ({versao})", re.fullmatch(r"\d+\.\d+\.\d+", versao) is not None)

    cabecalho = re.search(r"MACRO SAGE - VERSÃO (\S+)", ler("ImportadorSAGE.py"))
    check("cabeçalho da macro traz a mesma versão", cabecalho and cabecalho.group(1) == versao)

    readme = re.search(r"\*\*Versão atual:\*\* (\S+)", ler("README.md"))
    check("README ('Versão atual') traz a mesma versão", readme and readme.group(1) == versao)

    publicadas = re.findall(r"^## (\d+\.\d+\.\d+)", ler("CHANGELOG.md"), re.MULTILINE)
    check("a última versão publicada no CHANGELOG é a mesma", publicadas and publicadas[0] == versao)

    check("AGENTS.md é igual ao CLAUDE.md", ler("AGENTS.md") == ler("CLAUDE.md"))

    if falhas:
        print(f"\n{len(falhas)} checagem(ns) falharam.")
        raise SystemExit(1)
    print("Todas as checagens de consistência passaram.")


if __name__ == "__main__":
    main()
