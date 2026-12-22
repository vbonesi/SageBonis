# -*- coding: utf-8 -*-
"""Smoke test da EXPORTAÇÃO (lógica pura, sem LibreOffice): os defeitos do parecer técnico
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

Roda com: python tests/smoke_test_exportacao.py
"""
import importlib.util
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gramatica_sage import ler_latin1, registros_do_carregador  # noqa: E402
from smoke_test_roundtrip import FolhaFalsa  # noqa: E402

RAIZ_PROJETO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

falhas = []


def check(nome, cond):
    print(f"[{'OK' if cond else 'FALHOU'}] {nome}")
    if not cond:
        falhas.append(nome)


def carregar():
    caminho = os.environ.get("IMPORTADORSAGE_PY") or os.path.join(RAIZ_PROJETO, "ImportadorSAGE.py")
    spec = importlib.util.spec_from_file_location("mod_exportacao", caminho)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


CABECALHO = ["Origem", "Gera", "Comentario/Include", "ID", "NOME", "TIPO"]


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


def aba(nome, *linhas):
    return FolhaFalsa(nome, [list(CABECALHO)] + [list(linha) for linha in linhas])


def main():
    mod = carregar()
    base = tempfile.mkdtemp(prefix="sagebonis_exp_")
    try:
        # ===== A1: quebra de linha em valor ==========================================
        destino = os.path.join(base, "a1")
        os.makedirs(destino)
        pds = aba("pds",
                  ["pds.dat", "x", "", "P0", "Ativo anterior", "ANTIGO"],
                  ["pds.dat", "c", "", "P1", "linha1\nTIPO = ATIVADO", ""],
                  ["pds.dat", "x", "obs 1\nobs 2", "P2", "nome\r\ncom quebra", "X"],
                  ["pds.dat", "n", "comentário\nem duas linhas", "", "", ""],
                  ["inc.dat", "i", "A/pds.dat\n", "", "", ""])
        resultado = mod._exportar_folhas([pds], destino)
        check("A1: exportação sem erro", not resultado.erros)
        texto = ler_latin1(os.path.join(destino, "pds.dat"))
        regs = registros_do_carregador(texto)
        check("A1: o registro ativo anterior NÃO ganha atributo vindo do bloco comentado",
              ("PDS", (("ID", "P0"), ("NOME", "Ativo anterior"), ("TIPO", "ANTIGO"))) in regs)
        check("A1: no bloco comentado, toda linha começa com ';'",
              all(linha.startswith(";") for linha in texto.split("\n\n")[1].splitlines()))
        check("A1: a quebra no valor de bloco ativo vira espaço",
              ("PDS", (("ID", "P2"), ("NOME", "nome com quebra"), ("TIPO", "X"))) in regs)
        check("A1: comentário 'n' de várias linhas sai com ';' em cada linha",
              ";comentário\n;em duas linhas" in texto)
        check("A1: o carregador vê exatamente os dois registros ativos",
              [r[1][0] for r in regs] == [("ID", "P0"), ("ID", "P2")])
        check("A1: caminho de #include com quebra no fim sai numa linha só",
              ler_latin1(os.path.join(destino, "inc.dat")) == "#include A/pds.dat\n")
        check("A1: o status conta os valores com quebra (bloco c, bloco x, include)",
              resultado.quebras_de_linha == 3)
        check("A1: e o aviso aparece no texto do status", "quebra de linha" in resultado.avisos())

        cab_quebrado = FolhaFalsa("pds", [["Origem", "Gera", "Comentario/Include", "ID\nX"],
                                          ["h.dat", "x", "", "P9"]])
        destino_h = os.path.join(base, "a1h")
        os.makedirs(destino_h)
        r_h = mod._exportar_folhas([cab_quebrado], destino_h)
        check("A1: quebra de linha no cabeçalho também vira espaço e é contada",
              "\tID X = P9" in ler_latin1(os.path.join(destino_h, "h.dat")) and r_h.quebras_de_linha == 1)

        # ===== A2: Origem fora da pasta de destino ====================================
        raiz_a2 = os.path.join(base, "a2")
        destino = os.path.join(raiz_a2, "saida")
        os.makedirs(destino)
        absoluto = os.path.join(base, "absoluto.dat")
        pds = aba("pds",
                  ["../fora.dat", "x", "", "P1", "a", ""],
                  ["sub/../../fora2.dat", "x", "", "P2", "b", ""],
                  [absoluto, "x", "", "P3", "c", ""],
                  ["C:/Windows/pds.dat", "x", "", "P4", "d", ""],
                  ["ok/pds.dat", "x", "", "P5", "e", ""])
        resultado = mod._exportar_folhas([pds], destino)
        check("A2: '../fora.dat' não é gravado fora da pasta",
              not os.path.exists(os.path.join(raiz_a2, "fora.dat")))
        check("A2: 'sub/../../fora2.dat' também não",
              not os.path.exists(os.path.join(raiz_a2, "fora2.dat")))
        check("A2: caminho absoluto também não", not os.path.exists(absoluto))
        check("A2: caminho com letra de unidade também não",
              not [f for _, _, fs in os.walk(destino) for f in fs if "Windows" in f])
        check("A2: cada Origem recusada vira erro no status", len(resultado.erros) == 4)
        check("A2: as Origens válidas continuam sendo gravadas",
              os.path.isfile(os.path.join(destino, "ok", "pds.dat")))

        # ===== A3: .bak de várias gerações ============================================
        destino = os.path.join(base, "a3")
        os.makedirs(destino)
        with open(os.path.join(destino, "pds.dat"), "w", encoding="latin-1") as f:
            f.write("PDS\n\tID = ORIGINAL\n")
        for versao in ("V1", "V2", "V3"):
            mod._exportar_folhas([aba("pds", ["pds.dat", "x", "", versao, "", ""])], destino)
            # carimbo de tempo da pasta de rotação tem resolução de segundo
            pastas = [p for p in os.listdir(destino) if p.startswith("backup_")]
            for p in pastas:
                os.rename(os.path.join(destino, p), os.path.join(destino, "old_" + versao + "_" + p))
        conteudos = []
        for raiz, _, fs in os.walk(destino):
            for f in fs:
                conteudos.append(ler_latin1(os.path.join(raiz, f)))
        check("A3: o original sobrevive a três exportações seguidas",
              any("ID = ORIGINAL" in c for c in conteudos))
        check("A3: o .bak ao lado é a versão imediatamente anterior",
              "ID = V2" in ler_latin1(os.path.join(destino, "pds.dat.bak")))
        check("A3: o .dat tem a versão nova", "ID = V3" in ler_latin1(os.path.join(destino, "pds.dat")))
        check("A3: nenhum .tmp fica para trás",
              not [f for _, _, fs in os.walk(destino) for f in fs if f.endswith(".tmp")])

        destino = os.path.join(base, "a3b")
        os.makedirs(destino)
        mod._exportar_folhas([aba("pds", ["pds.dat", "x", "", "V1", "", ""])], destino)
        mod._exportar_folhas([aba("pds", ["pds.dat", "x", "", "V2", "", ""])], destino)
        r3 = mod._exportar_folhas([aba("pds", ["pds.dat", "x", "", "V3", "", ""])], destino)
        rotacionados = [os.path.join(r, f) for r, _, fs in os.walk(destino) for f in fs
                        if os.path.basename(r).startswith("backup_")]
        check("A3: o .bak anterior vai para backup_AAAAMMDD-HHMMSS/ em vez de ser apagado",
              len(rotacionados) == 1 and "ID = V1" in ler_latin1(rotacionados[0]))
        check("A3: e o status avisa", r3.backups_rotacionados == 1 and "backup_" in r3.avisos())

        # pasta de destino acessada por symlink: a rotação usa o caminho real
        real = os.path.join(base, "a3c", "real", "base")
        os.makedirs(real)
        atalho = os.path.join(base, "a3c", "atalho")
        os.symlink(real, atalho)
        for versao in ("V1", "V2", "V3"):
            r4 = mod._exportar_folhas([aba("pds", ["sub/pds.dat", "x", "", versao, "", ""])], atalho)
        rotacionados = [os.path.relpath(os.path.join(r, f), real)
                        for r, _, fs in os.walk(os.path.join(base, "a3c", "real")) for f in fs
                        if f.endswith(".bak") and os.path.join(r, f) != os.path.join(real, "sub", "pds.dat.bak")]
        check("A3: por symlink, o .bak antigo cai em backup_*/<origem>.bak",
              not r4.erros and rotacionados != []
              and all(c.startswith("backup_") and c.split(os.sep)[1:] == ["sub", "pds.dat.bak"]
                      for c in rotacionados))

        # várias exportações no mesmo segundo: cada rotação tem a sua pasta
        destino = os.path.join(base, "a3d")
        os.makedirs(destino)
        relogio = mod.time.strftime
        mod.time.strftime = lambda *_: "20260101-000000"
        try:
            for versao in ("V1", "V2", "V3", "V4"):
                mod._exportar_folhas([aba("pds", ["pds.dat", "x", "", versao, "", ""])], destino)
        finally:
            mod.time.strftime = relogio
        conteudos = "".join(ler_latin1(os.path.join(r, f)) for r, _, fs in os.walk(destino) for f in fs)
        check("A3: no mesmo segundo nenhuma geração é sobrescrita",
              all("ID = " + v in conteudos for v in ("V1", "V2", "V3", "V4")))

        # ===== A2: temporário não segue link simbólico ================================
        raiz_tmp = os.path.join(base, "tmp_link")
        destino = os.path.join(raiz_tmp, "saida")
        os.makedirs(destino)
        fora = os.path.join(raiz_tmp, "fora.txt")
        with open(fora, "w", encoding="latin-1") as f:
            f.write("INTOCADO")
        os.symlink(fora, os.path.join(destino, "pds.dat.tmp"))
        r5 = mod._exportar_folhas([aba("pds", ["pds.dat", "x", "", "V1", "", ""])], destino)
        saida = os.path.join(destino, "pds.dat")
        check("A2: um '.tmp' que já é link não é seguido",
              not r5.erros and ler_latin1(fora) == "INTOCADO")
        check("A2: e o .dat é um arquivo comum, não o link",
              not os.path.islink(saida) and "ID = V1" in ler_latin1(saida))
        os.chmod(saida, 0o640)
        mod._exportar_folhas([aba("pds", ["pds.dat", "x", "", "V2", "", ""])], destino)
        check("A3: o .dat novo mantém a permissão do anterior", os.stat(saida).st_mode & 0o777 == 0o640)

        # ===== B5: código desconhecido na coluna Gera =================================
        destino = os.path.join(base, "b5")
        os.makedirs(destino)
        resultado = mod._exportar_folhas([aba("pds",
                                              ["pds.dat", "X1", "", "P1", "", ""],
                                              ["pds.dat", "y", "", "P2", "", ""],
                                              ["pds.dat", " X ", "", "P3", "", ""],
                                              ["pds.dat", "q", "", "P4", "", ""])], destino)
        check("B5: códigos desconhecidos são contados", resultado.codigos_desconhecidos == 2)
        check("B5: e aparecem no status", "código desconhecido" in resultado.avisos())
        check("B5: ' X ' (com espaço e maiúscula) continua valendo como 'x'",
              ("PDS", (("ID", "P3"),)) in registros_do_carregador(ler_latin1(os.path.join(destino, "pds.dat"))))

        # ===== P1: entidade da lista da Geral sem aba ================================
        pds, pdf = aba("PDS"), aba("pdf")
        doc = DocFalso(aba("Geral"), pds, pdf)
        abas, sem_aba = mod._abas_da_lista(doc, ["pds", "pdf", "pdx", "cnf"])
        check("P1: as abas que existem são achadas, sem diferenciar maiúsculas",
              [a.getName() for a in abas] == ["PDS", "pdf"])
        check("P1: os nomes sem aba voltam, na ordem da lista", sem_aba == ["pdx", "cnf"])
        resultado = mod.ResultadoExportacao()
        resultado.entidades_sem_aba = sem_aba
        check("P1: e aparecem no status com os nomes",
              "2 entidade(s) da lista sem aba" in resultado.avisos() and "pdx, cnf" in resultado.avisos())
        check("P1: sem nome faltando, o status não ganha aviso", mod.ResultadoExportacao().avisos() == "")
    finally:
        shutil.rmtree(base, ignore_errors=True)

    if falhas:
        print(f"\n{len(falhas)} checagem(ns) falharam.")
        raise SystemExit(1)
    print("Todas as checagens do smoke test de exportação passaram.")


if __name__ == "__main__":
    main()
