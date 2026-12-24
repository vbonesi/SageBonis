# -*- coding: utf-8 -*-
"""Round-trip importar -> exportar no LibreOffice REAL, com as macros embutidas no .ods.

Cobre o que só o LibreOffice real mostra (a lógica pura está em test_roundtrip.py):

  * a importação TOTAL esvazia as abas de entidade que sobraram de uma base anterior (o .ods
    distribuído traz dados de demonstração; sem isso a exportação gravava arquivos de uma
    base dentro da outra);
  * 'grcmp .dat' (espaço no nome) NÃO sobrescreve a aba 'grcmp' (o _get_sheet ignora o
    espaço nas pontas);
  * valores que o Calc poderia interpretar (fórmula, número, data, texto longo) saem
    exatamente como entraram;
  * a exportação PARCIAL de uma aba não trunca o .dat que outra aba também alimenta;
  * exportar duas vezes dá os mesmos bytes (colunas em ordem determinística);
  * o status da importação conta ao usuário o que foi tratado de um jeito diferente;
  * a listra zebrada cobre as linhas de dados + 20 extras, na cor certa em cada linha e
    em todas as colunas, sem passar disso nem pintar o cabeçalho.
"""
import os
from types import SimpleNamespace

import pytest
from gramatica_sage import ler_bytes, ler_latin1, registros_do_carregador
from uno_harness import TesteUno

pytestmark = pytest.mark.uno

COR_PAR, COR_IMPAR = 0xFFFFFF, 0xF0F0F0
LINHAS_EXTRAS = 20
ABAS_COM_LISTRA = ("pds", "pdf", "pdf_1", "grcmp")

# Valores que o Calc tem motivo para interpretar (fórmula, número, data, texto longo...).
VALORES = {
    "V01": "=SUM(1+1)", "V02": "+5", "V03": "-7", "V04": "@x", "V05": "0012", "V06": "1E5",
    "V07": "TRUE", "V08": "1,5", "V09": "12/05/2024", "V10": "'aspas", "V11": "00:30",
    "V12": "1.0", "V13": "007.50", "V14": "=== X ===", "V15": "#REF!", "V16": "x" * 40000,
    "V17": "2024-01-02", "V18": "1/2", "V19": "0x1F", "V20": "a  b", "V21": "=cmd|calc",
    "V22": "100%", "V23": "1e-3", "V24": "--", "V25": "=", "V26": "com\u00a0nbsp",
}


def escrever(pasta, rel, texto):
    caminho = os.path.join(pasta, rel)
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "wb") as f:
        f.write(texto.encode("latin-1"))


def arquivos(pasta):
    """Caminhos relativos de todos os arquivos da pasta."""
    return {os.path.relpath(os.path.join(a, f), pasta) for a, _, fs in os.walk(pasta) for f in fs}


def gerar_base(pasta):
    linhas_pds = ["PDS"] + ["\t%s = %s" % (k, v) for k, v in VALORES.items()]
    escrever(pasta, "pds.dat", "#include A/pds.dat\n#include vazio/pds.dat\n")
    escrever(pasta, "A/pds.dat", "\n".join(linhas_pds) + "\n\nPDS\n\tID = P2\n")
    escrever(pasta, "vazio/pds.dat", "\n")
    # um .dat alimentado por DUAS abas: a do nome do arquivo (pdf_1: o #include) e a da entidade (pdf)
    escrever(pasta, "pdf_1.dat", "#include B/pdf.dat\nPDF\n\tID = F1\n\tPNT = P2\n")
    escrever(pasta, "B/pdf.dat", "PDF\n\tID = F2\n\tPNT = P2\n")
    # espaço no nome do arquivo
    escrever(pasta, "grcmp.dat", "GRCMP\n\tGRUPO = G1\n\tPNT = P2\n")
    escrever(pasta, "Z/grcmp .dat", "\n")
    escrever(pasta, "ocr.dat", "#include SAGE/ocr.dat.novo\n")
    # um .dat com o nome de uma aba de configuração não pode escrever em cima dela
    escrever(pasta, "geral.dat", "GERAL\n\tID = NAO_PODE\n")
    escrever(pasta, "SAGE/ocr.dat.novo", "OCR\n\tID = OCR1\n\tTEXTO = ok\n")


def ler_cores(t, aba):
    """Cor de fundo célula a célula, com duas linhas e uma coluna além do que a listra cobre: o
    resultado tem que ser o mesmo, qualquer que seja o jeito de pintar (linha por linha ou em lote)."""
    sheet = t.get_sheet(aba)
    ultima, n_cols = t.contar_linhas(aba) + LINHAS_EXTRAS, len(t.headers_de(aba))
    return SimpleNamespace(ultima=ultima, n_cols=n_cols, cor={
        (c, r): sheet.getCellByPosition(c, r).CellBackColor
        for r in range(ultima + 3) for c in range(n_cols + 1)})


@pytest.fixture(scope="module")
def cenario(tmp_path_factory):
    """Uma sessão do LibreOffice com todos os passos; os testes só conferem o que ela deixou."""
    base, saida, saida2, parcial = (str(tmp_path_factory.mktemp(nome))
                                    for nome in ("base", "saida", "saida2", "parcial"))
    gerar_base(base)
    s = SimpleNamespace(base=base, saida=saida, saida2=saida2, parcial=parcial)
    with TesteUno(porta=2500) as t:
        # uma aba de entidade com dados de uma base anterior (a planilha distribuída vem sem nenhuma)
        t.doc.Sheets.insertNewByName("aba_velha", t.doc.Sheets.getCount())
        for linha, valores in enumerate([("Origem", "Gera", "Comentario/Include"),
                                         ("velha.dat", "n", "lixo de uma base anterior")]):
            for coluna, valor in enumerate(valores):
                t.definir_celula("aba_velha", coluna, linha, valor)
        t.definir_celula("Geral", 0, 3, base)
        t.definir_celula("Geral", 0, 6, saida)
        t.chamar_macro("importar_dats")
        s.status_importacao = t.ler_celula("Geral", 1, 3)
        s.linhas_aba_velha = t.contar_linhas("aba_velha")
        s.caminho_na_geral = t.ler_celula("Geral", 0, 3)
        s.abas = list(t.doc.Sheets.ElementNames)
        s.grcmp = t.ler_aba("grcmp")
        s.cores = {aba: ler_cores(t, aba) for aba in ABAS_COM_LISTRA}

        t.chamar_macro("exportar_dats")
        s.status_exportacao = t.ler_celula("Geral", 1, 6)
        t.definir_celula("Geral", 0, 6, saida2)
        t.chamar_macro("exportar_dats")

        # exportação parcial de UMA aba
        t.definir_celula("Geral", 0, 6, parcial)
        t.ativar_aba("pdf")
        t.chamar_macro("exportar_parcial")

        # importação PARCIAL (aba ativa): reimporta só a entidade
        s.linhas_pdf_antes = t.contar_linhas("pdf")
        t.ativar_aba("pds")
        t.chamar_macro("importar_parcial")
        s.status_importacao_parcial = t.ler_celula("Geral", 1, 3)
        s.linhas_pdf_depois = t.contar_linhas("pdf")
        s.linhas_ocr_depois = t.contar_linhas("ocr")
        s.pds_reimportada = t.ler_aba("pds")
    return s


# ===== importação total ==============================================================
@pytest.mark.parametrize("trecho", [
    "concluída com sucesso",
    "NÃO importada(s) porque o nome coincide com uma aba de configuração/relatório: geral",
    "arquivo(s) vazio(s)",
    "esvaziadas",
])
def test_status_da_importacao(cenario, trecho):
    assert trecho in cenario.status_importacao


def test_aba_de_base_anterior_e_esvaziada(cenario):
    assert cenario.linhas_aba_velha == 0


def test_aba_de_configuracao_nao_e_tocada(cenario):
    assert cenario.caminho_na_geral == cenario.base


def test_arquivo_com_espaco_no_nome_cai_na_aba_certa(cenario):
    """'grcmp .dat' não cria a aba 'grcmp ' nem sobrescreve o bloco do grcmp.dat da raiz."""
    assert [n for n in cenario.abas if n != n.strip()] == []
    assert "G1" in [linha.get("GRUPO") for linha in cenario.grcmp]


@pytest.mark.parametrize("aba", ABAS_COM_LISTRA)
def test_listra_zebrada(cenario, aba):
    c = cenario.cores[aba]
    # linhas de dados + extras, na cor certa e em todas as colunas
    assert [pos for pos, cor in c.cor.items() if 1 <= pos[1] <= c.ultima and pos[0] < c.n_cols
            and cor != (COR_IMPAR if pos[1] % 2 else COR_PAR)] == []
    # não passa da última linha extra nem da última coluna
    alem = [(col, c.ultima + d) for col in range(c.n_cols) for d in (1, 2)] + [(c.n_cols, 1), (c.n_cols, 2)]
    assert [pos for pos in alem if c.cor[pos] != -1] == []
    # o cabeçalho não recebe a cor da listra
    assert c.cor[(0, 0)] not in (COR_PAR, COR_IMPAR)


# ===== exportação total ==============================================================
def test_exportacao_total_conclui(cenario):
    assert "concluída com sucesso" in cenario.status_exportacao


def test_valores_perigosos_saem_como_entraram(cenario):
    regs = registros_do_carregador(ler_latin1(os.path.join(cenario.saida, "A", "pds.dat")))
    atributos = next(dict(r[1]) for r in regs if r[0] == "PDS" and "V01" in dict(r[1]))
    assert atributos == VALORES


def test_grava_exatamente_os_arquivos_da_base(cenario):
    """Vazio, com espaço no nome e fora de .dat são recriados; nada de outra base nem .bak."""
    assert arquivos(cenario.saida) == {
        "pds.dat", "A/pds.dat", "vazio/pds.dat", "pdf_1.dat", "B/pdf.dat", "grcmp.dat",
        "Z/grcmp .dat", "ocr.dat", "SAGE/ocr.dat.novo"}


@pytest.mark.parametrize("pasta", ["saida", "parcial"])
def test_arquivo_de_duas_abas_sai_inteiro(cenario, pasta):
    """Também na exportação parcial só da aba 'pdf': o #include vem da aba 'pdf_1'."""
    regs = registros_do_carregador(ler_latin1(os.path.join(getattr(cenario, pasta), "pdf_1.dat")))
    assert ("#include", "B/pdf.dat") in regs
    assert ("PDF", (("ID", "F1"), ("PNT", "P2"))) in regs


def test_exportar_duas_vezes_da_os_mesmos_bytes(cenario):
    gravados2 = arquivos(cenario.saida2)
    assert [rel for rel in arquivos(cenario.saida)
            if rel not in gravados2 or ler_bytes(os.path.join(cenario.saida, rel))
            != ler_bytes(os.path.join(cenario.saida2, rel))] == []


# ===== parciais ======================================================================
def test_exportacao_parcial_grava_so_os_arquivos_da_aba(cenario):
    assert "A/pds.dat" not in arquivos(cenario.parcial)


def test_importacao_parcial_so_mexe_na_entidade_pedida(cenario):
    assert "Importação parcial concluída" in cenario.status_importacao_parcial
    assert "esvaziadas" not in cenario.status_importacao_parcial
    assert cenario.linhas_pdf_depois == cenario.linhas_pdf_antes
    assert cenario.linhas_ocr_depois >= 1


def test_importacao_parcial_devolve_o_valor_perigoso_intacto(cenario):
    assert "=SUM(1+1)" in [linha.get("V01") for linha in cenario.pds_reimportada]
