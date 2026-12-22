# SageBonis — contexto para agentes

`AGENTS.md` é cópia exata deste arquivo: edite aqui e copie para lá (o teste de consistência confere). Uso, colunas,
garantias do round-trip e testes estão no [README](README.md); não repita aqui.

## Regras

- Repositório **público** (GPLv3): nenhum dado real de base, nome de empresa ou cliente, nem contato pessoal. Bases de
  teste são sintéticas.
- Escopo: só import/export de `.dat` com edição em massa no meio. Recursos avançados (verificador, unificação de
  pontos, assistente de protocolo/IED) ficam na variante privada, fora daqui; não se carregam nem se empilham aqui.
  Correção de import/export pode ser portada à mão, uma a uma.
- `.dat` sai sempre em Latin-1 (ISO-8859-1). Nunca grave `.dat` em UTF-8.
- Regras gerais (domínio, dados sensíveis, Git) em `~/.claude/CLAUDE.md`. Pendências do Victor ficam na página
  SageBonis do [Notion](https://app.notion.com/p/4130473d5eea819d82cfc8952da1ea45), não no repositório.

## Arquivos

| Arquivo | Papel |
|---|---|
| `ImportadorSAGE.py` | a macro inteira (parser, importação, exportação, formatação, status). Fonte da verdade |
| `SageBonis.ods` | a planilha (ZIP ODF): abas, cópia da macro em `Scripts/python/`, menu e barra `SageBonis` |
| `sync_macro.py` | `status` / `inject` / `extract` entre o `.py` e a cópia do `.ods` |
| `tests/` | smoke tests sem LibreOffice e testes UNO; `python tests/run_all.py` |
| `CHANGELOG.md` | histórico de versões |
| `docs/historico/` | registros superados (auditoria de 28/10/2026) |

## Como mexer

- Depois de editar a macro: `python sync_macro.py inject` e commit do `.py` com o `.ods` juntos. A CI reprova se
  divergirem, roda `ruff check .` e a suíte com LibreOffice.
- Abas de configuração (`Geral`, `MaisUsadas`, `EntidadeAtributoValor`, `opmsk`, `Cores`) são protegidas; só as
  células de entrada ficam desbloqueadas. Escrita de macro em célula bloqueada é ignorada em silêncio pelo LibreOffice.
- Posições da aba Geral, códigos da Gera e nomes de abas são constantes no topo de `ImportadorSAGE.py`.
- Release: atualize `__version__`, o cabeçalho da macro, o "Versão atual" do README e o `CHANGELOG.md` **antes** do
  `inject`; publique a release no GitHub com o `.ods` anexado.
- `auditoria/` fica fora do Git.

## Histórico do repositório

Em 21/12/2026 o histórico público foi reescrito (`git filter-repo`): saíram a variante Completa, nomes de empresa e
cliente e o telefone de contato de todas as versões, e os `.ods` das releases v1.0.0 e v1.0.1 foram trocados. Hashes
anteriores a essa data não valem mais. As refs antigas dos PRs #1 a #4 ainda existem no GitHub até o suporte
removê-las.
