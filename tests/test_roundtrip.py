# -*- coding: utf-8 -*-
"""ROUND-TRIP importação -> exportação (lógica pura, sem LibreOffice).

Cada caso é um defeito que o round-trip tinha de verdade, medido no carregador do SAGE
(`AtualizaBD fria fonte`):

  1. .dat VAZIO referenciado por #include não era recriado: o carregador ABORTA a carga
     inteira se o arquivo incluído não existe.
  2. Duas abas alimentando o MESMO .dat (a do nome do arquivo + a da entidade dos blocos)
     gravavam uma por cima da outra: parte do conteúdo ia parar no .bak.
  3. Linha fora do formato (um rodapé sem ';', p.ex. "Arquivo gerado automaticamente por ...")
     sumia sem aviso.
  4. Registro com ';ENTIDADE' (comentário) no meio: o carregador o trata como UM registro; o
     parser o partia em um bloco sem atributos (rejeitado) + atributos órfãos.
  5. #include de arquivo que não termina em '.dat' (ocr.dat.novo, pdd.dat.rgv) nunca era
     importado, e o #include passava a apontar para um arquivo inexistente.
  6. Atributo repetido no bloco: o dict ficava só com o último e o anterior sumia.
  7. Espaço não-quebrável (válido em Latin-1) virava espaço comum.
  8. Ordem de colunas dependia da ordem de um set (muda a cada execução).
  9. Arquivo 'grcmp .dat' (espaço no nome) virava a aba 'grcmp ' que sobrescrevia a 'grcmp'.
 10. Bloco de uma entidade num arquivo de pasta sem o .dat dessa entidade virava órfão.

A régua é a GRAMÁTICA DO CARREGADOR (tests/gramatica_sage.py): dois textos que dão os mesmos
registros são a mesma base para o SAGE, mesmo que o arquivo mude de formato.
"""
import os
import re
from types import SimpleNamespace

import pytest
from gramatica_sage import ler_bytes, ler_latin1, registros_do_carregador
from planilha_falsa import FolhaFalsa


def round_trip(mod, origem, destino):
    """importação (_ler_base) -> planilha (_montar_matriz_aba) -> exportação (_exportar_folhas)."""
    dados, importacao = mod._ler_base(origem)
    folhas = [FolhaFalsa(ent, mod._montar_matriz_aba(pontos, [])[1]) for ent, pontos in dados.items()]
    resultado = mod._exportar_folhas(folhas, destino)
    return dados, resultado.erros, importacao


def escrever(pasta, rel, texto, encoding="latin-1"):
    caminho = os.path.join(pasta, rel)
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "wb") as f:
        f.write(texto.encode(encoding))


def arquivos(pasta):
    """Caminhos relativos de todos os arquivos da pasta."""
    return sorted(os.path.relpath(os.path.join(a, f), pasta) for a, _, fs in os.walk(pasta) for f in fs)


def gerar_base(origem):
    escrever(origem, "pds.dat",
             "#include A/pds.dat\n#include vazio/pds.dat\n#include B/pdf_1.dat\n"
             ";#include comentado/pds.dat\n")
    escrever(origem, "A/pds.dat",
             ";cabeçalho do arquivo\nPDS\n\tID = P1\n\tNOME = Posição Testé\n"
             "\tOBSRV = com\u00a0nbsp\n\tNOME = Nome repetido\n\n"
             "PDS\n\tID = P2\n\tTAC = T1\n\tNOME = termina com nbsp\u00a0\n"
             "\nArquivo gerado automaticamente por gerador-exemplo versao 1.0.")
    escrever(origem, "vazio/pds.dat", "\n\n")
    # (2) arquivo com cabeçalho/#include + blocos de OUTRA entidade que não a do nome
    escrever(origem, "B/pdf_1.dat", "#include B/outro/pdf.dat\nPDF\n\tID = F1\n\tPNT = P1\n")
    escrever(origem, "B/outro/pdf.dat", "PDF\n\tID = F2\n\tPNT = P2\n")
    # (4) tag ativa + ';ENTIDADE' comentado + atributos soltos = UM registro para o carregador
    escrever(origem, "e2m.dat",
             "E2M\n; Planilha: X\n;E2M\n;\tIDPTO = ANTIGO\nIDPTO = P1\nMAP = TRIPS\nTIPO = PDS\n\n"
             "E2M\n\tIDPTO = P2\n\tMAP = IMPED\n\tTIPO = PDS\n")
    # (5) include de arquivo que não termina em .dat; e um backup que NÃO é incluído
    escrever(origem, "ocr.dat", "#include SAGE/ocr.dat.novo\nRodape fora de bloco, sem ponto e virgula\n")
    escrever(origem, "SAGE/ocr.dat.novo", "OCR\n\tID = OCR1\n\tTEXTO = ok\n")
    escrever(origem, "SAGE/ocr.dat.bak", "OCR\n\tID = OCR_VELHO\n")
    # (9) espaço no nome do arquivo
    escrever(origem, "grcmp.dat", "GRCMP\n\tGRUPO = G1\n\tPNT = P1\n")
    escrever(origem, "X/grcmp .dat", "GRCMP\n\tGRUPO = G2\n\tPNT = P2\n")
    escrever(origem, "Z/grcmp .dat", "\n")  # vazio: a linha-marca cai na aba do nome do arquivo
    # (10) bloco CNF num arquivo de pasta que não tem cnf.dat
    escrever(origem, "cnf.dat", "CNF\n\tID = C1\n")
    escrever(origem, "Y/lsc.dat", "LSC\n\tID = L1\n\nCNF\n\tID = C2\n\tLSC = L1\n")
    # UTF-8 (a macro importa utf-8 e exporta latin-1)
    escrever(origem, "tac.dat", "TAC\n\tID = T1\n\tNOME = Ligação\n", encoding="utf-8")


@pytest.fixture(scope="module")
def rt(mod, tmp_path_factory):
    """A base de teste depois de um round-trip completo. Os testes só leem."""
    base = tmp_path_factory.mktemp("roundtrip")
    origem, destino = str(base / "orig"), str(base / "saida")
    os.makedirs(destino)
    gerar_base(origem)
    dados, erros, importacao = round_trip(mod, origem, destino)

    def texto(*partes):
        return ler_latin1(os.path.join(destino, *partes))

    def registros(*partes):
        return registros_do_carregador(texto(*partes))

    return SimpleNamespace(origem=origem, destino=destino, dados=dados, erros=erros,
                           importacao=importacao, texto=texto, registros=registros)


def test_termina_sem_erro(rt):
    assert not rt.erros


def test_01_arquivo_vazio_incluido_e_recriado(rt):
    # o carregador o lê como arquivo sem registros
    assert rt.registros("vazio", "pds.dat") == []
    # vazio/pds.dat e 'Z/grcmp .dat'
    assert rt.importacao.arquivo_vazio == 2


def test_02_duas_abas_no_mesmo_arquivo(rt):
    regs = rt.registros("B", "pdf_1.dat")
    assert ("#include", "B/outro/pdf.dat") in regs
    assert ("PDF", (("ID", "F1"), ("PNT", "P1"))) in regs
    assert not [f for f in arquivos(rt.destino) if f.endswith(".bak")]


def test_03_linha_fora_do_formato_vira_comentario(rt):
    linhas = [linha for linha in rt.texto("A", "pds.dat").splitlines()
              if "Arquivo gerado automaticamente por gerador-exemplo" in linha]
    assert linhas
    assert all(linha.startswith(";") for linha in linhas)
    assert ";Rodape fora de bloco, sem ponto e virgula" in rt.texto("ocr.dat")
    assert rt.importacao.preservadas >= 2


def test_04_registro_com_entidade_comentada_no_meio(rt):
    regs = [r for r in rt.registros("e2m.dat") if r[0] != "#include"]
    assert len(regs) == 2
    assert ("E2M", (("IDPTO", "P1"), ("MAP", "TRIPS"), ("TIPO", "PDS"))) in regs
    assert all(r[1] for r in regs), "há registro sem atributo"


def test_05_include_que_nao_termina_em_dat(rt):
    assert ("OCR", (("ID", "OCR1"), ("TEXTO", "ok"))) in rt.registros("SAGE", "ocr.dat.novo")
    # .dat.bak não é incluído por ninguém: fica de fora
    assert "SAGE/ocr.dat.bak" not in arquivos(rt.destino)


def test_06_atributo_repetido(rt):
    # vale o último; o anterior fica como comentário
    assert ("PDS", (("ID", "P1"), ("NOME", "Nome repetido"),
                    ("OBSRV", "com\u00a0nbsp"))) in rt.registros("A", "pds.dat")
    assert "NOME = Posição Testé" in rt.texto("A", "pds.dat")
    assert rt.importacao.repetidos >= 1


def test_07_espaco_nao_quebravel_e_preservado(rt):
    texto = rt.texto("A", "pds.dat")
    assert "com\u00a0nbsp" in texto
    # inclusive na borda do valor (o carregador o mantém; str.strip() o comia)
    assert "NOME = termina com nbsp\u00a0\n" in texto


def test_08_ordem_de_colunas_deterministica(mod, rt):
    cabecalho = mod._montar_matriz_aba(rt.dados["pds"], [])[0]
    assert cabecalho[3:] == ["ID", "NOME", "OBSRV", "TAC"]  # ordem de primeira aparição
    # a prioridade da MaisUsadas continua mandando
    assert mod._montar_matriz_aba(list(reversed(rt.dados["pds"])), ["TAC"])[0][3] == "TAC"


def test_09_espaco_no_nome_do_arquivo(rt):
    gravados = arquivos(rt.destino)
    assert "X/grcmp .dat" in gravados
    assert "Z/grcmp .dat" in gravados  # vazio
    # não derruba o grcmp.dat da raiz
    assert ("GRCMP", (("GRUPO", "G1"), ("PNT", "P1"))) in rt.registros("grcmp.dat")
    assert [k for k in rt.dados if k != k.strip()] == []


def test_10_entidade_em_pasta_sem_o_dat_dela(rt):
    assert ("CNF", (("ID", "C2"), ("LSC", "L1"))) in rt.registros("Y", "lsc.dat")


def test_utf8_sai_em_latin1(rt):
    assert b"Liga\xe7\xe3o" in ler_bytes(os.path.join(rt.destino, "tac.dat"))


def test_m1_falha_de_leitura_vai_para_o_status(mod, tmp_path, monkeypatch):
    base = str(tmp_path)
    escrever(base, "pds.dat", "#include A/pds.dat\n")
    escrever(base, "A/pds.dat", "PDS\n\tID = P1\n")
    alvo = os.path.join(base, "A", "pds.dat")

    def open_falha(caminho, *a, **k):
        if os.path.abspath(caminho) == alvo:
            raise PermissionError(13, "Permission denied", caminho)
        return open(caminho, *a, **k)

    with monkeypatch.context() as m:
        m.setattr(mod, "open", open_falha, raising=False)
        _, importacao = mod._ler_base(base)
    assert len(importacao.falhas_leitura) == 1
    assert "pds.dat" in importacao.falhas_leitura[0]
    status = importacao.status_final("total")
    assert status.startswith("ERRO")
    assert "sucesso" not in status

    # a importação seguinte começa sem as falhas da anterior
    _, seguinte = mod._ler_base(base)
    assert not seguinte.falhas_leitura
    assert len(importacao.falhas_leitura) == 1
    assert seguinte.status_final("total") == "Importação total concluída com sucesso!"


def test_b6_arquivos_utf8_sao_contados(mod, tmp_path):
    escrever(str(tmp_path), "tac.dat", "TAC\n\tID = T1\n\tNOME = Ligação\n", encoding="utf-8")
    escrever(str(tmp_path), "pds.dat", "PDS\n\tID = P1\n")  # ASCII puro: não conta
    _, importacao = mod._ler_base(str(tmp_path))
    assert importacao.arquivos_utf8 == 1
    assert "UTF-8" in importacao.avisos()


def test_todos_os_registros_da_original_estao_na_saida(rt):
    """E vice-versa, na visão do carregador."""
    def todos_registros(pasta):
        return sorted(
            ((rel, r) for rel in arquivos(pasta)
             if re.search(r"\.dat(\.[^.]+)?$", rel) and not rel.endswith(".bak")
             and rel != "tac.dat"  # em UTF-8 na original: vira Latin-1 de propósito
             for r in registros_do_carregador(ler_latin1(os.path.join(pasta, rel)))), key=repr)

    original, saida = todos_registros(rt.origem), todos_registros(rt.destino)
    assert [x for x in original if x not in saida] == []
    assert [x for x in saida if x not in original] == []


def test_round_trip_e_estavel(mod, rt, tmp_path):
    """Importar a saída e exportar de novo dá os mesmos bytes."""
    destino2 = str(tmp_path)
    round_trip(mod, rt.destino, destino2)
    gravados2 = arquivos(destino2)
    assert [rel for rel in arquivos(rt.destino)
            if rel not in gravados2
            or ler_bytes(os.path.join(rt.destino, rel)) != ler_bytes(os.path.join(destino2, rel))] == []
