# -*- coding: utf-8 -*-
"""Harness reutilizável para testes UNO reais (LibreOffice headless) do
ImportadorSAGE.py. Cuida do ciclo de vida completo: sobe o soffice, copia +
injeta a macro atual numa cópia DESCARTÁVEL do SageBonis.ods real (nunca
escreve no arquivo rastreado), conecta via UNO, oferece helpers de leitura/
escrita de abas, e limpa tudo ao final (documento, processo, profile, cópia).

Requer 'soffice' no PATH e o módulo 'uno' (python3-uno / vem com o LibreOffice).
SAGEBONIS_SOFFICE permite selecionar outro executável quando o PATH aponta
para uma instalação diferente da usada pelo módulo 'uno'.

Uso típico:
    from uno_harness import TesteUno
    with TesteUno() as t:
        t.chamar_macro("importar_dats")
        linhas = t.ler_aba("PDS")

Cada instância usa uma porta TCP e um profile/cópia próprios (isolados por
tempfile), então é seguro rodar vários testes em sequência ou até em paralelo
com portas diferentes.
"""
import os
import shutil
import subprocess
import sys
import tempfile
import time

_RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ODS_REAL = os.path.join(_RAIZ, "SageBonis.ods")
PY_ATUAL = os.path.join(_RAIZ, "ImportadorSAGE.py")
_SYNC_MACRO = os.path.join(_RAIZ, "sync_macro.py")


class TesteUno:
    __test__ = False  # não é um caso de teste: o pytest coletaria pelo prefixo "Test"

    def __init__(self, porta=2100, timeout_conexao=60,
                 ods_origem=None, py_origem=None):
        """ods_origem/py_origem: por padrão usa SageBonis.ods +
        ImportadorSAGE.py (injetando o .py na cópia, garantindo que o
        teste sempre rode contra o código MAIS RECENTE). Passe outros caminhos
        pra testar outras combinações -- ex.: paridade de import/export contra
        o SageBonis.ods da raiz (Trilha Simples)."""
        self.porta = porta
        self.timeout_conexao = timeout_conexao
        self.ods_origem = ods_origem or ODS_REAL
        self.py_origem = py_origem or PY_ATUAL
        self.profile_dir = None
        self.copia_ods = None
        self.processo = None
        self.doc = None
        self.desktop = None
        self.ctx = None

    def __enter__(self):
        self.profile_dir = tempfile.mkdtemp(prefix="sagebonis_lo_profile_")
        fd, self.copia_ods = tempfile.mkstemp(suffix=".ods", prefix="sagebonis_teste_")
        os.close(fd)
        shutil.copy2(self.ods_origem, self.copia_ods)
        subprocess.run(
            [sys.executable, _SYNC_MACRO, "inject", "--ods", self.copia_ods,
             "--py", self.py_origem, "--no-backup"],
            check=True, capture_output=True,
        )
        self.processo = subprocess.Popen(
            [os.environ.get("SAGEBONIS_SOFFICE", "soffice"),
             "--headless", "--norestore", "--nologo",
             "--accept=socket,host=localhost,port=%d;urp;" % self.porta,
             "-env:UserInstallation=file://%s" % self.profile_dir],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        try:
            self._conectar()
            self.doc = self._abrir_doc()
        except BaseException:
            # O 'with' não chama __exit__ quando __enter__ falha: sem isto o soffice ficava aberto.
            self.__exit__(None, None, None)
            raise
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        try:
            if self.doc is not None:
                self.doc.close(False)
        except Exception:  # noqa: BLE001 -- encerrar o soffice é melhor esforço
            pass
        if self.processo is not None:
            self.processo.terminate()
            try:
                self.processo.wait(timeout=10)
            except subprocess.TimeoutExpired:
                self.processo.kill()
        if self.profile_dir and os.path.isdir(self.profile_dir):
            shutil.rmtree(self.profile_dir, ignore_errors=True)
        if self.copia_ods and os.path.exists(self.copia_ods):
            os.remove(self.copia_ods)
        return False

    def _conectar(self):
        import uno
        local_ctx = uno.getComponentContext()
        resolver = local_ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local_ctx)
        inicio = time.time()
        ultimo_erro = None
        while time.time() - inicio < self.timeout_conexao:
            try:
                self.ctx = resolver.resolve(
                    "uno:socket,host=localhost,port=%d;urp;StarOffice.ComponentContext" % self.porta)
                self.desktop = self.ctx.ServiceManager.createInstanceWithContext(
                    "com.sun.star.frame.Desktop", self.ctx)
                return
            except Exception as e:  # noqa: BLE001 -- o soffice ainda sobe; tenta de novo até o prazo
                ultimo_erro = e
                time.sleep(0.5)
        raise RuntimeError(
            "Não conseguiu conectar ao soffice na porta %d após %ds: %s"
            % (self.porta, self.timeout_conexao, ultimo_erro))

    def _abrir_doc(self):
        from com.sun.star.beans import PropertyValue
        p = PropertyValue()
        p.Name = "Hidden"
        p.Value = True
        url = "file://" + self.copia_ods
        return self.desktop.loadComponentFromURL(url, "_blank", 0, (p,))

    def chamar_macro(self, nome_funcao, *args):
        provider = self.doc.getScriptProvider()
        try:
            script = provider.getScript(
                "vnd.sun.star.script:ImportadorSAGE.py$%s?language=Python&location=document" % nome_funcao)
        except Exception as e:  # noqa: BLE001 -- traduz o erro do framework de scripts
            # Sem o provider de script Python o LibreOffice devolve um erro genérico do
            # framework de scripts, que não diz o que falta (parecer B2).
            raise RuntimeError(
                "O LibreOffice não conseguiu carregar a macro Python '%s' do documento (%s: %s). "
                "Provável causa: falta o provider de script Python do LibreOffice "
                "(no Debian/Ubuntu, o pacote libreoffice-script-provider-python; a CI o instala). "
                "Para rodar só os testes sem LibreOffice: pytest -m \"not uno\""
                % (nome_funcao, type(e).__name__, e)) from e
        return script.invoke(args, (), ())

    def sheet_existe(self, nome):
        return self.doc.Sheets.hasByName(nome)

    def get_sheet(self, nome):
        return self.doc.Sheets.getByName(nome)

    def ativar_aba(self, nome):
        """Torna a aba indicada ativa, para testar macros cujo comportamento
        depende da seleção atual (por exemplo, exportar_parcial)."""
        self.doc.getCurrentController().setActiveSheet(self.get_sheet(nome))

    def ler_aba(self, nome_aba):
        """Lê uma aba inteira como lista de dicts (header->valor), ignorando
        linhas totalmente vazias."""
        sheet = self.get_sheet(nome_aba)
        cursor = sheet.createCursor()
        cursor.gotoEndOfUsedArea(False)
        n_linhas = cursor.RangeAddress.EndRow + 1
        n_cols = cursor.RangeAddress.EndColumn + 1
        dados = sheet.getCellRangeByPosition(0, 0, n_cols - 1, n_linhas - 1).getDataArray()
        headers = [str(c) for c in dados[0]]
        linhas = []
        for row in dados[1:]:
            if not any(str(c).strip() for c in row):
                continue
            linhas.append({headers[i]: str(row[i]) for i in range(len(headers))})
        return linhas

    def contar_linhas(self, nome_aba):
        if not self.sheet_existe(nome_aba):
            return 0
        return len(self.ler_aba(nome_aba))

    def headers_de(self, nome_aba):
        sheet = self.get_sheet(nome_aba)
        cursor = sheet.createCursor()
        cursor.gotoEndOfUsedArea(False)
        addr = cursor.getRangeAddress()
        return [sheet.getCellByPosition(c, 0).getString() for c in range(addr.EndColumn + 1)]

    def escrever_linha(self, nome_aba, linha_num, valores):
        """Escreve vários campos numa linha (0-indexed) de uma aba, casando
        por nome de cabeçalho já existente na aba."""
        sheet = self.get_sheet(nome_aba)
        headers = self.headers_de(nome_aba)
        col = {h: i for i, h in enumerate(headers)}
        for campo, valor in valores.items():
            sheet.getCellByPosition(col[campo], linha_num).setString(valor)

    def definir_celula(self, nome_aba, col, linha, valor):
        """Escreve numa célula por coordenada direta (0-indexed) -- útil pra
        abas não-tabulares como 'Geral' (caminhos de importação/exportação)."""
        self.get_sheet(nome_aba).getCellByPosition(col, linha).setString(valor)

    def ler_celula(self, nome_aba, col, linha):
        return self.get_sheet(nome_aba).getCellByPosition(col, linha).getString()

    def proxima_linha_livre(self, nome_aba):
        sheet = self.get_sheet(nome_aba)
        cursor = sheet.createCursor()
        cursor.gotoEndOfUsedArea(False)
        return cursor.RangeAddress.EndRow + 1
