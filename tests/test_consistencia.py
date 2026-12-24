# -*- coding: utf-8 -*-
"""Consistência entre arquivos que precisam andar juntos (sem LibreOffice).

  * a versão da macro (`__version__` em ImportadorSAGE.py) é a mesma do cabeçalho da macro,
    do "Versão atual" do README e da última versão publicada no CHANGELOG.md;
  * AGENTS.md é cópia do CLAUDE.md (o mesmo contexto para agentes diferentes).
"""
import os
import re

import pytest
from conftest import RAIZ_PROJETO


def ler(nome):
    with open(os.path.join(RAIZ_PROJETO, nome), encoding="utf-8") as f:
        return f.read()


def test_versao_tem_o_formato_x_y_z(mod):
    assert re.fullmatch(r"\d+\.\d+\.\d+", mod.__version__)


@pytest.mark.parametrize("arquivo, padrao", [
    ("ImportadorSAGE.py", r"MACRO SAGE - VERSÃO (\S+)"),
    ("README.md", r"\*\*Versão atual:\*\* (\S+)"),
    ("CHANGELOG.md", r"(?m)^## (\d+\.\d+\.\d+)"),  # a primeira é a última publicada
])
def test_versao_igual_em_todo_lugar(mod, arquivo, padrao):
    achado = re.search(padrao, ler(arquivo))
    assert achado, f"{arquivo} não traz a versão"
    assert achado.group(1) == mod.__version__


def test_agents_e_copia_do_claude():
    assert ler("AGENTS.md") == ler("CLAUDE.md")
