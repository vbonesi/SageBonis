# SageBonis — edição em massa da base do SAGE no LibreOffice Calc

**Versão atual:** 1.0.2

A planilha `SageBonis.ods` importa os arquivos `.dat` de uma base do **SAGE** (Sistema Aberto de Gerenciamento de
Energia), põe cada entidade numa aba para edição em massa e exporta de volta para `.dat`. Faz só isso, de propósito.

Histórico de versões: [CHANGELOG](CHANGELOG.md). Próximos passos: [Roadmap](#roadmap). Licença: GPLv3.

## Instalação

Baixe o `SageBonis.ods` da [última release](https://github.com/vbonesi/SageBonis/releases/latest) (ou use o do
repositório), abra no LibreOffice Calc e **habilite as macros do documento**. A macro já vem embutida na planilha
(`Scripts/python/ImportadorSAGE.py`, `location=document`), sem instalação à parte. Para não ver o aviso a cada
abertura: `Ferramentas > Opções > LibreOffice > Segurança > Segurança de macros`.

Também dá para usar o `ImportadorSAGE.py` como macro do usuário: copie para
`%APPDATA%\LibreOffice\4\user\Scripts\python` (Windows) ou `~/.config/libreoffice/4/user/Scripts/python/` (Linux),
ou cole em `Ferramentas > Macros > Organizar macros > Python...`. O `4` pode variar com a versão do LibreOffice.

## Uso

Na aba **Geral**:

| Célula | Conteúdo |
|---|---|
| A4 | pasta da base a importar (caminho absoluto); status em B4 |
| A7 | pasta de destino da exportação; status em B7 |
| C14 em diante | entidades das operações parciais, só o nome (ex.: `pds`) |

Os comandos ficam no menu e na barra **SageBonis**; a aba Geral tem botões para as operações totais.

| Comando | Botão | Macro | O que faz |
|---|---|---|---|
| Importar DATs | Importar arquivos .dats (Geral) | `importar_dats` | lê a pasta inteira e preenche as abas; aba de entidade sem `.dat` nessa pasta é esvaziada |
| Importar Parcial | — | `importar_parcial` | na Geral, as entidades da lista; numa aba de entidade, só ela |
| Exportar DATs | Exportar arquivos .dats (Geral) | `exportar_dats` | grava todas as abas de entidade na pasta de destino |
| Exportar Parcial | — | `exportar_parcial` | na Geral, as entidades da lista; numa aba de entidade, só ela |
| Atualizar Cores | Verificar Cores (Cores) | `atualizar_amostras_cores` | pinta a amostra (coluna L) com o RGB das colunas F a H |

Cada aba de entidade tem as colunas `Origem` (o `.dat` de destino), `Gera` e `Comentario/Include`, seguidas dos
atributos. A coluna **Gera** decide o que a exportação faz com a linha:

| Gera | Sai no `.dat` como |
|---|---|
| `x` | bloco ativo |
| `c` | bloco comentado (cada linha com `;`) |
| `n` | comentário simples, com o texto de `Comentario/Include` |
| `i` | `#include` do caminho em `Comentario/Include` |
| `u` | `#include` comentado |
| `q` ou vazio | nada (linha ignorada) |

### Abas de configuração

`Geral`, `MaisUsadas`, `EntidadeAtributoValor`, `opmsk` e `Cores` ficam fora da importação e da exportação e são
protegidas. `MaisUsadas` define a ordem das abas, a cor de cada uma e a prioridade das colunas de atributo.
`EntidadeAtributoValor` é só referência. `opmsk` ajuda a calcular as máscaras de bits do protocolo 61850. `Cores`
guarda o tema.

### Atalhos de teclado

Cada um configura no seu LibreOffice: `Ferramentas > Personalizar... > Teclado`, categoria `Macros do LibreOffice`,
macro em `SageBonis.ods > ImportadorSAGE` (embutida; a planilha precisa estar aberta) ou
`Minhas Macros > ImportadorSAGE`. Sugestão: `importar_dats` Ctrl+Shift+S, `importar_parcial` Ctrl+Shift+D,
`exportar_dats` Ctrl+Shift+W, `exportar_parcial` Ctrl+Shift+E.

## O que o round-trip garante

Importar e exportar de volta não perde nada que o carregador do SAGE leia. Foi conferido carregando a base original e
a exportada no carregador (`AtualizaBD fria fonte`) e comparando todos os registros lidos. Para isso:

- **`.dat` vazio** que algum `#include` aponta vira uma linha `n` vazia e sai como `;` (sem ele o SAGE aborta a carga).
- **`#include` de arquivo que não termina em `.dat`** (`ocr.dat.novo`) é seguido e importado; backups e variantes que
  nenhum `#include` ativo aponta ficam de fora.
- **Um `.dat` alimentado por mais de uma aba** sai inteiro, uma vez só, também na exportação parcial.
- **Registro com `;ENTIDADE` no meio** continua sendo um registro só.
- **Linha fora do formato** vira comentário; **atributo repetido** no bloco: vale o último, o anterior vira comentário.
- **`.dat` com nome de aba de configuração** (`geral.dat`) não é importado.
- **Encoding:** lê em UTF-8 e, se não for UTF-8 válido, em Latin-1; exporta sempre em Latin-1 (ISO-8859-1), o que o
  SAGE espera. Travessões, aspas curvas, reticências e marcadores viram o equivalente simples; outro caractere sem
  equivalente vira `?`. O espaço não-quebrável é preservado.
- **Estável:** a ordem das colunas não muda, e exportar duas vezes dá os mesmos bytes.

Normalizações sem efeito para o SAGE: atributo vazio (`OBSRV =`) é omitido, comentários vão para o topo do bloco, a
ordem dos atributos segue a planilha, linhas em branco e `# include` são padronizados, e o fim de linha é o do sistema
onde a planilha roda (LF no Linux, CRLF no Windows).

## Exportação: o que é recusado e o que é guardado

- O arquivo novo é gravado num temporário exclusivo (não segue link simbólico) e só então troca de lugar com o antigo.
- O anterior vira `<arquivo>.bak`. Um `.bak` que já existia vai para `backup_AAAAMMDD-HHMMSS/` (uma pasta por
  exportação), então o original sobrevive a várias exportações.
- Origem fora da pasta de destino (`../`, caminho absoluto, letra de unidade) não é gravada e dá erro no status.
- O status conta o que ficou de fora ou foi ajustado: linha sem Origem, código desconhecido na Gera, quebra de linha
  dentro de um valor (vira espaço), caracteres trocados por `?` e `.bak` guardados.
- Na exportação parcial pela lista da Geral, o status diz quais entidades não têm aba; se nenhuma tiver, nada é
  exportado.
- Na importação, arquivo que não pôde ser lido aparece como **ERRO** no status, e os lidos em UTF-8 com acento são
  contados, porque voltam em Latin-1.

## Desenvolvimento

O `ImportadorSAGE.py` da raiz é a fonte da verdade; o `.ods` guarda uma cópia. O `sync_macro.py` sincroniza as duas
sem abrir o LibreOffice:

```bash
python sync_macro.py status    # diff; sai com 1 se divergirem
python sync_macro.py inject    # .py -> .ods (cria .ods.bak, mantém mimetype primeiro e sem compressão)
python sync_macro.py extract   # .ods -> .py
```

Depois de editar a macro, rode `inject` e faça commit do `.py` com o `.ods`.

```bash
python -m pytest                 # tudo
python -m pytest -m "not uno"    # só os testes sem LibreOffice
python -m pytest -k bloco        # só os testes com "bloco" no nome
```

Os testes usam [pytest](https://pytest.org) 7 ou mais novo. Os marcados com `uno` precisam do LibreOffice e de um
Python que enxergue o módulo `uno`, em geral o do sistema. Se o pacote de pytest da distribuição não estiver
instalado, um ambiente que enxergue os pacotes do sistema resolve:

```bash
/usr/bin/python3 -m venv --system-site-packages .venv && .venv/bin/pip install pytest
SAGEBONIS_SOFFICE=/usr/bin/soffice .venv/bin/python -m pytest  # escolhe o LibreOffice, se houver mais de um
```

| Teste | Confere |
|---|---|
| `test_parser.py` | parser de `.dat`: blocos, comentários, includes, encodings, CRLF |
| `test_roundtrip.py` | round-trip em lógica pura contra a gramática do carregador (`gramatica_sage.py`) |
| `test_exportacao.py` | quebra de linha em valor, Origem fora da pasta, `.bak` em várias gerações, código desconhecido |
| `test_consistencia.py` | versão igual na macro, no README e no CHANGELOG; `AGENTS.md` igual ao `CLAUDE.md` |
| `test_uno_roundtrip.py` | LibreOffice real: importa e exporta numa cópia do `.ods` e compara byte a byte |
| `test_uno_perdas.py` | LibreOffice real: valores que o Calc poderia interpretar, aba esvaziada, arquivo compartilhado, listra das linhas |
| `test_uno_volume.py` | LibreOffice real: ~50 mil blocos; reprova acima de 30 s na importação ou 3 s na exportação |

Os testes UNO nunca escrevem no `.ods` rastreado. A CI (`.github/workflows/testes.yml`) roda em todo push e PR:
`ruff check .` (regras em `ruff.toml`), `sync_macro.py status` e a suíte completa com LibreOffice.

## Roadmap

O foco continua sendo importar, editar em massa e exportar sem surpresa. Em aberto:

- [ ] Reescrever `parse_dat_file` como máquina de estados.

Verificador de base, unificação de pontos e assistente de protocolo/IED existem numa variante privada, fora deste
repositório. Melhorias de import/export podem ser trazidas de lá à mão.

## Contato

Victor Bonesi. Dúvidas, bugs ou sugestões: abra uma [issue](https://github.com/vbonesi/SageBonis/issues).
