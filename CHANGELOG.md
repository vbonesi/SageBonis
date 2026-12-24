# Changelog

Mudanças relevantes do SageBonis. Versões publicadas têm *release* no GitHub com o
`SageBonis.ods` (macro embutida) anexado.

## Não publicado

- **Manutenção:** os avisos da importação ficam num objeto `ResultadoImportacao`, um por importação, no lugar
  do estado global `ACUMULADO_IMPORTACAO`. Sem mudança no que a macro faz nem nos textos do status.
- **Testes:** a suíte passa a usar pytest (`python -m pytest`; `-m "not uno"` pula os que precisam do LibreOffice) e
  o `tests/run_all.py` sai. O harness UNO conecta assim que o LibreOffice responde, sem a espera fixa de 20 s.

## 1.0.2 — 22/12/2026

Correções do parecer técnico de 21/12/2026 e da revisão da documentação de 22/12/2026.

- **Exportação:** quebra de linha dentro de um valor, cabeçalho ou caminho de `#include` vira espaço e é
  contada no status. Num bloco comentado (`c`), a continuação saía sem `;` e virava atributo do registro
  ativo anterior. Comentário `n` de várias linhas sai com `;` em cada linha.
- **Exportação:** Origem que sai da pasta de destino (`../`, caminho absoluto, letra de unidade) é
  recusada com erro no status.
- **Exportação:** o `.bak` anterior não é mais apagado: vai para uma pasta `backup_AAAAMMDD-HHMMSS/` nova
  na pasta de destino, uma por exportação. O arquivo novo é gravado num temporário exclusivo (não segue
  link simbólico) e trocado com `os.replace`.
- **Exportação:** código desconhecido na coluna "Gera" é contado no status.
- **Importação:** arquivo que não pôde ser lido aparece como ERRO no status (antes só no console, e a
  importação terminava "com sucesso"). Arquivos lidos em UTF-8 com acento são contados.
- **Manutenção:** preâmbulo comum dos quatro pontos de entrada, código morto removido, `.gitignore`
  corrigido, lint (`ruff`) e permissões mínimas na CI, Dependabot para as actions, versão única
  (`__version__`) conferida por teste, este CHANGELOG.
- **Planilha:** a célula de contato da aba Geral aponta para as Issues do GitHub.
- **Exportação parcial:** um nome da lista da aba Geral sem aba correspondente aparece no status (antes era
  pulado sem aviso); se nenhum tiver aba, nada é exportado e o status diz quais faltam.
- **Planilha:** os caminhos de exemplo das células A4 e A7 da aba Geral passam a ser genéricos.
- **Macro:** o cabeçalho deixa de repetir o histórico de versões, que fica só neste arquivo.

## 1.0.1 — 15/12/2026

- Importação mais rápida em bases grandes: as linhas alternadas são pintadas em lote (teste de volume de
  7,2 s para 1,9 s).

## 1.0.0 — 01/12/2026

- Primeira versão estável: round-trip de importação e exportação sem perda de dados, conferido contra o
  carregador do SAGE. Teste de volume com 50 mil blocos.

## 0.9.3

- Reincorporada a sanitização para ISO-8859-1 na exportação, evitando erros quando há caracteres Unicode
  (aspas curvas, travessões, etc.) que não existem no encoding esperado pelo SAGE.

## 0.9.2

- Por Felipe Santos: a macro pode vir embutida no próprio `SageBonis.ods` (executada com `location=document`), dispensando
  a instalação manual. Compatível com LibreOffice Flatpak. Busca de abas tolerante a maiúsculas e
  minúsculas e tratamento de erros mais seguro. Menu e barra de ferramentas `SageBonis` dentro do ODS.
