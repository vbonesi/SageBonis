# -*- coding: utf-8 -*-
"""Fixtures comuns a todos os testes."""
import importlib.util
import os

import pytest

RAIZ_PROJETO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


@pytest.fixture(scope="session")
def mod():
    """O ImportadorSAGE.py carregado como módulo, sem LibreOffice.

    IMPORTADORSAGE_PY permite apontar para uma cópia alterada da macro (teste de mutação: cada
    defeito corrigido tem que fazer ao menos um teste falhar quando reintroduzido)."""
    caminho = os.environ.get("IMPORTADORSAGE_PY") or os.path.join(RAIZ_PROJETO, "ImportadorSAGE.py")
    spec = importlib.util.spec_from_file_location("ImportadorSAGE_teste", caminho)
    modulo = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(modulo)
    return modulo
