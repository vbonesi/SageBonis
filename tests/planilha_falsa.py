# -*- coding: utf-8 -*-
"""Planilha mínima em memória: só o que a exportação lê de uma aba e de um documento."""


class _Faixa:
    def __init__(self, linhas):
        self.linhas = linhas

    def getDataArray(self):
        return tuple(tuple(r) for r in self.linhas)


class _Cursor:
    def __init__(self, n_linhas, n_colunas):
        self.n_linhas, self.n_colunas = n_linhas, n_colunas

    def gotoEndOfUsedArea(self, _):
        pass

    def getRangeAddress(self):
        class _Endereco:
            pass
        e = _Endereco()
        e.EndRow, e.EndColumn = self.n_linhas - 1, self.n_colunas - 1
        return e


class FolhaFalsa:
    def __init__(self, nome, matriz):
        self.nome, self.matriz = nome, matriz

    def getName(self):
        return self.nome

    def createCursor(self):
        return _Cursor(len(self.matriz), len(self.matriz[0]))

    def getCellRangeByPosition(self, c0, r0, c1, r1):
        return _Faixa([linha[c0:c1 + 1] for linha in self.matriz[r0:r1 + 1]])


class _AbasFalsas:
    """O bastante de doc.getSheets() para _get_sheet: nomes case-sensitive no getByName."""

    def __init__(self, folhas):
        self.folhas = list(folhas)

    def hasByName(self, nome):
        return any(f.getName() == nome for f in self.folhas)

    def getByName(self, nome):
        return next(f for f in self.folhas if f.getName() == nome)

    def getCount(self):
        return len(self.folhas)

    def getByIndex(self, i):
        return self.folhas[i]


class DocFalso:
    def __init__(self, *folhas):
        self.abas = _AbasFalsas(folhas)

    def getSheets(self):
        return self.abas
